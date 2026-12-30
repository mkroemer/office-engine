import { describe, expect, test } from 'bun:test'
import { getLocalHistory, subscribeLocalHistory } from '../src/collab/hosts'
import { DocumentClient } from '../src/core/worker/client'
import { CollabHub } from '../src/collab/hub'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { TOO_LARGE, type Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import { conflictsX, transformX, type XOp } from '../src/collab/xlsx-ops'
import { ARRAY_PART, INSERT_KEPT, type Range, type SheetOp } from '../src/core/xlsx/types'
import { ZipArchive } from '../src/core/zip'
import { openSource } from '../src/core/source'
import { book, rows, type CellSpec } from './xlsx-builder'

const S = (n: string) => `${import.meta.dir}/../playground/public/samples/${n}`
const file = (n: string) => Bun.file(S(n)) as unknown as Blob
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
/** a seeded random stream in [0, 1) */
const lcg = (seed: number) => () => ((seed = (seed * 1664525 + 1013904223) % 4294967296) / 4294967296)

async function open(hub: CollabHub, name: string, latency: () => number) {
  const client = await DocumentClient.open(file('sample.xlsx'), { worker: false })
  await client.call('xlsx.load', 0)
  await sleep(50)
  const collab = startCollab(client, { transport: new MemoryTransport(hub, latency), room: 'x', user: { name } })
  return { client, collab }
}

async function settle(cs: Collab[]) {
  for (let i = 0; i < 300; i++) {
    await sleep(10)
    // (the queue as it is at the call: what arrives while it is waited for is not in it, so asked again below)
    const queues = cs.map((c) => c.session.idle())
    await Promise.all(queues)
    if (cs.every((c, k) => c.session.idle() === queues[k]) && cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

/** shown text + style css of the first rows / cols of every sheet */
async function dump(client: DocumentClient) {
  const meta = client.info.xlsx!
  const out: unknown[] = []
  for (const s of meta.sheets) {
    await client.call('xlsx.load', s.index)
    await sleep(20)
    const b = await client.call('xlsx.block', s.index, 0, 40)
    out.push(s.name, b.rows.map((r) => [r.r, r.cells.map((c) => [c[0], c[1], c[2]])]))
  }
  // the shared style table must be identical (style indexes are exchanged by paint-format ops)
  const zip = await ZipArchive.open(await openSource(await client.call('save')))
  out.push(new TextDecoder().decode(await zip.bytes('xl/styles.xml')))
  return JSON.stringify(out)
}

describe('collab xlsx', () => {
  test('undo and redo say when their range is the whole sheet, not the cells that changed', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bo', () => 0)
    await settle([a.collab, b.collab])
    const both = async () => {
      const undone = await a.client.call('xlsx.undo')
      await settle([a.collab, b.collab])
      const redone = await a.client.call('xlsx.redo')
      await settle([a.collab, b.collab])
      return [undone?.sheetwide, redone?.sheetwide]
    }
    const ops: SheetOp[] = [
      { op: 'colWidth', c0: 0, c1: 0, px: 200 },
      { op: 'freeze', rows: 1, cols: 0 },
      { op: 'hideRows', a: 5, b: 6, hidden: true },
      { op: 'filter', range: { r0: 0, c0: 0, r1: 5, c1: 2 } },
    ]
    for (const op of ops) {
      await a.client.call('xlsx.sheetOp', 0, op)
      await settle([a.collab, b.collab])
      expect([op.op, ...(await both())]).toEqual([op.op, true, true])
    }
    await a.client.call('xlsx.set', 0, [{ r: 11, c: 9, input: 'a cell' }])
    await settle([a.collab, b.collab])
    expect(await both()).toEqual([undefined, undefined])
  })

  test('local history reports the session stack across rename, new edits and undo/redo', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    await settle([a.collab])
    let notifications = 0
    const off = subscribeLocalHistory(a.client, () => notifications++)
    await a.client.call('xlsx.set', 0, [{ r: 11, c: 9, input: 'before rename' }])
    await settle([a.collab])
    expect(getLocalHistory(a.client)).toEqual({ undo: 1, redo: 0 })
    await a.client.call('xlsx.bookOp', { op: 'rename', index: 0, name: 'Renamed' })
    await settle([a.collab])
    // a renamed sheet moves nothing in the record of the edit before it
    expect(getLocalHistory(a.client)).toEqual({ undo: 1, redo: 0 })
    await a.client.call('xlsx.set', 0, [{ r: 11, c: 9, input: 'after rename' }])
    await settle([a.collab])
    expect(getLocalHistory(a.client)).toEqual({ undo: 2, redo: 0 })
    await a.client.call('xlsx.undo')
    expect(getLocalHistory(a.client)).toEqual({ undo: 1, redo: 1 })
    expect((await a.client.call('xlsx.cell', 0, 11, 9))?.value).toBe('before rename')
    await a.client.call('xlsx.redo')
    expect(getLocalHistory(a.client)).toEqual({ undo: 2, redo: 0 })
    expect((await a.client.call('xlsx.cell', 0, 11, 9))?.value).toBe('after rename')
    await a.client.call('xlsx.undo')
    await a.client.call('xlsx.undo')
    expect(getLocalHistory(a.client)).toEqual({ undo: 0, redo: 2 })
    expect((await a.client.call('xlsx.cell', 0, 11, 9))?.value ?? '').toBe('')
    expect(notifications).toBeGreaterThan(4)
    off(); a.collab.close(); a.client.destroy()
    expect(getLocalHistory(a.client)).toBeUndefined()
  })

  test('a sheet added after a delete is not the one a slower copy deletes, though it has its file name', async () => {
    const hub = new CollabHub()
    let slow = 0
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bo', () => slow)
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.bookOp', { op: 'add', name: 'Old' })
    await settle([a.collab, b.collab])
    const names = (c: typeof a) => c.client.info.xlsx!.sheets.map((s) => s.name)
    const had = names(a)
    const old = had.indexOf('Old')
    const path = a.client.info.xlsx!.sheets[old].path
    slow = 100
    await a.client.call('xlsx.bookOp', { op: 'delete', index: old })
    await a.client.call('xlsx.bookOp', { op: 'add', name: 'New' })
    expect(a.client.info.xlsx!.sheets.find((s) => s.name === 'New')!.path).toBe(path)
    // (not told of it yet)
    expect(names(b)).toEqual(had)
    await b.client.call('xlsx.bookOp', { op: 'delete', index: old })
    await settle([a.collab, b.collab])
    expect(names(a)).toEqual(had.map((n) => (n === 'Old' ? 'New' : n)))
    expect(await dump(b.client)).toBe(await dump(a.client))
    a.collab.close(); b.collab.close(); a.client.destroy(); b.client.destroy()
  })

  for (const start of [7, 11, 23, 42, 99]) test(`concurrent cell edits, formatting, structure and undo converge (seed ${start})`, async () => {
    // the edits come from their own stream, so a seed always gives the same script; the latencies, drawn whenever a
    // message happens to be sent, have theirs
    const rand = lcg(start)
    const delay = lcg(start + 1000)
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => Math.floor(delay() * 6))
    const b = await open(hub, 'Bob', () => Math.floor(delay() * 6))
    await settle([a.collab, b.collab])
    const before = await dump(a.client)

    const ops: Promise<unknown>[] = []
    const run = (p: Promise<unknown>) => ops.push(p.catch((e) => console.error(e)))
    for (let i = 0; i < 70; i++) {
      const who = rand() < 0.5 ? a : b
      const x = rand()
      const r = Math.floor(rand() * 12)
      const c = Math.floor(rand() * 5)
      if (x < 0.45) run(who.client.call('xlsx.set', 0, [{ r, c, input: rand() < 0.3 ? `=A${r + 2}*2` : `v${i}` }]))
      else if (x < 0.65) run(who.client.call('xlsx.format', 0, { r0: r, c0: c, r1: r + 1, c1: c + 1 }, rand() < 0.5 ? { b: rand() < 0.5 } : { fill: rand() < 0.5 ? '#ffee00' : '#00ccff' }))
      else if (x < 0.72) run(who.client.call('xlsx.sheetOp', 0, { op: rand() < 0.6 ? 'insertRows' : 'deleteRows', at: r, n: 1 }))
      else if (x < 0.8) run(who.client.call('xlsx.undo'))
      else if (x < 0.85) run(who.client.call('xlsx.redo'))
      else if (x < 0.92) run(who.client.call('xlsx.sheetOp', 0, { op: 'colWidth', c0: c, c1: c, px: 40 + i }))
      else run(who.client.call('xlsx.sheetOp', 0, { op: 'fill', range: { r0: r, c0: c, r1: r + 2, c1: c }, dir: 'down' }))
      if (rand() < 0.4) await sleep(Math.floor(rand() * 5))
    }
    await Promise.all(ops)
    await settle([a.collab, b.collab])
    const da = await dump(a.client)
    const db = await dump(b.client)
    // the edits took effect (how many values survive depends on how the concurrent deletes, undos and fills interleave)
    expect(da).not.toBe(before)
    expect(da).toMatch(/"v\d+"/)
    expect(da).toBe(db)

    // a late joiner replays the log to the same workbook
    const c = await open(hub, 'Cid', () => 0)
    await settle([a.collab, b.collab, c.collab])
    expect(await dump(c.client)).toBe(da)

    // sheet list operations go through the hub order
    await Promise.all([a.client.call('xlsx.bookOp', { op: 'add', name: 'Extra' }), b.client.call('xlsx.bookOp', { op: 'rename', index: 1, name: 'Renamed' })])
    await settle([a.collab, b.collab, c.collab])
    const names = (x: DocumentClient) => x.info.xlsx!.sheets.map((s) => s.name).join(',')
    expect(names(a.client)).toBe(names(b.client))
    expect(names(c.client)).toBe(names(a.client))
    expect(names(a.client)).toContain('Renamed')
    expect(names(a.client)).toContain('Extra')
    for (const x of [a, b, c]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)

  test('N1-019: a duplicated sheet is the same copy for every participant, also for one that joins later', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 1)
    const b = await open(hub, 'Bob', () => 3)
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.set', 0, [{ r: 30, c: 0, input: 'copied' }])
    await b.client.call('xlsx.bookOp', { op: 'duplicate', index: 0 })
    await settle([a.collab, b.collab])
    const names = (x: DocumentClient) => x.info.xlsx!.sheets.map((s) => s.name).join(',')
    expect(names(a.client)).toBe(names(b.client))
    expect(names(a.client).split(',').slice(0, 2)).toEqual(['Sales', 'Sales (2)'])
    const c = await open(hub, 'Cid', () => 0)
    await settle([a.collab, b.collab, c.collab])
    expect(names(c.client)).toBe(names(a.client))
    for (const x of [a, b, c]) {
      await x.client.call('xlsx.load', 1)
      await sleep(30)
      const blk = await x.client.call('xlsx.block', 1, 30, 31)
      expect(blk.rows[0]?.cells[0]?.[1]).toBe('copied')
    }
    for (const x of [a, b, c]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)

  for (const lag of [[0, 6], [6, 0], [3, 3]]) test(`text with line breaks (wrap style, grown row) against concurrent formatting and row heights converges (latency ${lag})`, async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => lag[0])
    const b = await open(hub, 'Bob', () => lag[1])
    await settle([a.collab, b.collab])
    /** cells, style table and the row heights saved for the first sheet */
    const state = async (client: DocumentClient) => {
      const zip = await ZipArchive.open(await openSource(await client.call('save')))
      const xml = new TextDecoder().decode(await zip.bytes(client.info.xlsx!.sheets[0].path))
      const rows = [...xml.matchAll(/<row [^>]*>/g)].map((m) => `${/ r="(\d+)"/.exec(m[0])?.[1]}:${/ ht="([^"]+)"/.exec(m[0])?.[1] ?? ''}`)
      return (await dump(client)) + rows.join(' ')
    }
    await Promise.all([
      a.client.call('xlsx.set', 0, [{ r: 20, c: 6, input: 'one\ntwo\nthree' }]),
      b.client.call('xlsx.format', 0, { r0: 22, c0: 6, r1: 22, c1: 6 }, { i: true }),
      b.client.call('xlsx.sheetOp', 0, { op: 'rowHeight', r0: 20, r1: 20, px: 24 }),
      b.client.call('xlsx.set', 0, [{ r: 22, c: 7, input: 'x\ny' }]),
    ])
    await settle([a.collab, b.collab])
    const sa = await state(a.client)
    expect(sa).toContain(JSON.stringify('one\ntwo\nthree'))
    expect(sa).toBe(await state(b.client))
    await Promise.all([a.client.call('xlsx.undo'), b.client.call('xlsx.set', 0, [{ r: 20, c: 7, input: 'p\nq' }])])
    await settle([a.collab, b.collab])
    expect(await state(a.client)).toBe(await state(b.client))
    const c = await open(hub, 'Cid', () => 0)
    await settle([a.collab, b.collab, c.collab])
    expect(await state(c.client)).toBe(await state(a.client))
    for (const x of [a, b, c]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)

  // A rebase rolls a local formatting op back, and the styles it derived with it. The index it freed is then given to
  // another style: what was derived *from* that index before must not be reused for it.
  test('a style index freed by a rebase and derived again formats like one never freed', async () => {
    const fmt = (id: string, r: number, c: number, patch: object) => ({ t: 'fmt', id, sheet: '', range: { r0: r, c0: c, r1: r, c1: c }, patch })
    const run = async (rebased: boolean) => {
      const client = await DocumentClient.open(file('sample.xlsx'), { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(20)
      const sheet = client.info.xlsx!.sheets[0].path
      const apply = async (op: ReturnType<typeof fmt>) => (await client.direct('collab.xlsx.apply', { ...op, sheet } as never)).rec as number
      // D5 (currency) turns blue
      await apply(fmt('0', 4, 3, { fill: '#00ccff' }))
      if (rebased) {
        // D3 (currency): yellow derives a new style, blue on top of it is the style D5 already has
        const yellow = await apply(fmt('p1', 2, 3, { fill: '#ffee00' }))
        const blue = await apply(fmt('p2', 2, 3, { fill: '#00ccff' }))
        await client.direct('collab.xlsx.revert', blue)
        await client.direct('collab.xlsx.revert', yellow)
      }
      // F3 (percent): bold takes the freed index, blue is derived from it
      await apply(fmt('1', 2, 5, { b: true }))
      await apply(fmt('2', 2, 5, { fill: '#00ccff' }))
      const out = await dump(client)
      client.destroy()
      return out
    }
    const plain = await run(false)
    // F3 is still a percentage
    expect(JSON.parse(plain)[1][2][1][5][1]).toBe('8.4%')
    const got = await run(true)
    expect(JSON.parse(got)[1][2][1][5][1]).toBe('8.4%')
    expect(got).toBe(plain)
  })

  test('QA 3: a cell typed while a collaborator sorts its rows goes with its row, a formula typed reading its row', async () => {
    const hub = new CollabHub()
    const mk = async (name: string) => {
      const client = await DocumentClient.open(file('sample.xlsx'), { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(50)
      const transport = new MemoryTransport(hub, () => 0)
      return { client, transport, collab: startCollab(client, { transport, room: 'sorted', user: { name } }) }
    }
    const a = await mk('Ann')
    const b = await mk('Bob')
    await settle([a.collab, b.collab])
    const [J, K, L] = [30, 31, 32]
    const R = 60
    // number, name: 3 c / 1 a / 2 b / 4 d, away from the sample's own cells
    const rows: [number, string][] = [[3, 'c'], [1, 'a'], [2, 'b'], [4, 'd']]
    await a.client.call('xlsx.set', 0, rows.flatMap(([n, t], i) => [{ r: R + i, c: J, input: String(n) }, { r: R + i, c: K, input: t }]))
    await settle([a.collab, b.collab])
    const shown = async (x: typeof a) => {
      const blk = await x.client.call('xlsx.block', 0, R, R + 4)
      return blk.rows.filter((r) => r.r >= R && r.r < R + 4).map((r) => [J, K, L].map((c) => String(r.cells.find((cell) => cell[0] === c)?.[1] ?? '')).join(' ').trim())
    }
    expect(await shown(b)).toEqual(['3 c', '1 a', '2 b', '4 d'])
    // offline, Bob writes next to "3 c" (its first row): a name, and a formula of its number
    b.transport.drop()
    await b.client.call('xlsx.set', 0, [{ r: R, c: K, input: 'C!' }, { r: R, c: L, input: `=AE${R + 1}*10` }])
    // Ann's sort is sequenced first: "3 c" is the third row now
    const res = await a.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: R, c0: J, r1: R + 3, c1: L }, col: J })
    expect(res.sorted).toEqual([1, 2, 0, 3])
    await settle([a.collab])
    expect(await shown(a)).toEqual(['1 a', '2 b', '3 c', '4 d'])
    b.transport.connect()
    await settle([a.collab, b.collab])
    expect(await shown(a)).toEqual(['1 a', '2 b', '3 C! 30', '4 d'])
    expect(await shown(b)).toEqual(['1 a', '2 b', '3 C! 30', '4 d'])
    // the other order: Bob's sort (descending), offline; Ann's edit of a row is sequenced first and moves with it
    b.transport.drop()
    await b.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: R, c0: J, r1: R + 3, c1: L }, col: J, desc: true })
    await a.client.call('xlsx.set', 0, [{ r: R, c: K, input: 'A!' }])
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    expect(await shown(a)).toEqual(['4 d', '3 C! 30', '2 b', '1 A!'])
    expect(await shown(b)).toEqual(['4 d', '3 C! 30', '2 b', '1 A!'])
    for (const x of [a, b]) x.collab.close()
    for (const x of [a, b]) x.client.destroy()
  })

  test('a list given to cells by one collaborator is the list for all; what it refuses is refused where it is typed, and follows rows', async () => {
    const hub = new CollabHub()
    const mk = async (name: string) => {
      const client = await DocumentClient.open(file('sample.xlsx'), { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(50)
      const transport = new MemoryTransport(hub, () => 0)
      return { client, transport, collab: startCollab(client, { transport, room: 'lists', user: { name } }) }
    }
    const a = await mk('Ann')
    const b = await mk('Bob')
    await settle([a.collab, b.collab])
    // away from the sample's own cells
    const [J, R] = [30, 60]
    const rule = async (x: typeof a, r: number) => (await x.client.call('xlsx.cell', 0, r, J))?.validation
    const shown = async (x: typeof a, r: number) => String((await x.client.call('xlsx.block', 0, r, r + 1)).rows[0]?.cells.find((c) => c[0] === J)?.[1] ?? '')
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: R, c0: J, r1: R + 3, c1: J }, rule: { values: ['low', 'high'] } })
    await settle([a.collab, b.collab])
    expect(await rule(b, R + 3)).toEqual({ type: 'list', dropdown: true, values: ['low', 'high'], strict: true })
    expect((await b.client.call('xlsx.listValues', 0, R, J)).values).toEqual(['low', 'high'])
    // Bob types a value the list does not take: refused here, nothing shared, nothing of his to undo
    const before = getLocalHistory(b.client)
    expect(await b.client.call('xlsx.set', 0, [{ r: R, c: J, input: 'middle' }], { validate: true }).then(() => null, (e: Error) => e.message)).toBe('This cell takes a value of its list only.')
    expect(getLocalHistory(b.client)).toEqual(before)
    await b.client.call('xlsx.set', 0, [{ r: R, c: J, input: 'high' }], { validate: true })
    await settle([a.collab, b.collab])
    expect(await shown(a, R)).toBe('high')
    expect(await shown(b, R)).toBe('high')
    // what Bob undid can be redone after a value was refused, and after a list taken away where there is none
    await b.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    const undone = getLocalHistory(b.client)
    expect(undone?.redo).toBe(1)
    await b.client.call('xlsx.set', 0, [{ r: R, c: J, input: 'middle' }], { validate: true }).catch(() => null)
    expect(getLocalHistory(b.client)).toEqual(undone)
    await b.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: R + 40, c0: J, r1: R + 40, c1: J }, rule: null })
    await settle([a.collab, b.collab])
    expect(getLocalHistory(b.client)).toEqual(undone)
    await b.client.call('xlsx.redo')
    await settle([a.collab, b.collab])
    expect(await shown(a, R)).toBe('high')
    // offline, Ann lists other values for the same cells; Bob's rows, sequenced first, push them down: so is her list
    a.transport.drop()
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: R, c0: J, r1: R + 3, c1: J }, rule: { values: ['a', 'b', 'c'], strict: false } })
    await b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: R, n: 2 })
    await settle([b.collab])
    a.transport.connect()
    await settle([a.collab, b.collab])
    for (const x of [a, b]) {
      expect(await rule(x, R)).toBeUndefined()
      expect(await rule(x, R + 2)).toEqual({ type: 'list', dropdown: true, values: ['a', 'b', 'c'], strict: false })
      expect(await rule(x, R + 5)).toEqual({ type: 'list', dropdown: true, values: ['a', 'b', 'c'], strict: false })
      expect(await rule(x, R + 6)).toBeUndefined()
    }
    // each takes back what they did: the other's list, and a column made wider before it, are not undone with it
    await a.client.call('xlsx.sheetOp', 0, { op: 'colWidth', c0: J, c1: J, px: 150 })
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: R + 10, c0: J, r1: R + 11, c1: J }, rule: { values: ['Ann'] } })
    await settle([a.collab, b.collab])
    await b.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: R + 20, c0: J, r1: R + 21, c1: J }, rule: { values: ['Bob'] } })
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.undo')
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    for (const x of [a, b]) {
      expect(await rule(x, R + 10)).toBeUndefined()
      expect((await rule(x, R + 20))?.values).toEqual(['Bob'])
    }
    // the cells a list names, while columns moved before them elsewhere: the cells meant
    a.transport.drop()
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: R + 30, c0: J, r1: R + 30, c1: J }, rule: { source: '$A$2:$A$4' } })
    await b.client.call('xlsx.sheetOp', 0, { op: 'insertCols', at: 0, n: 1 })
    await settle([b.collab])
    a.transport.connect()
    await settle([a.collab, b.collab])
    for (const x of [a, b]) expect((await x.client.call('xlsx.cell', 0, R + 30, J + 1))?.validation?.source).toBe('$B$2:$B$4')
    await a.client.call('xlsx.sheetOp', 0, { op: 'deleteCols', at: 0, n: 1 })
    await settle([a.collab, b.collab])
    // the same file for both
    const rules = async (x: typeof a) => {
      const zip = await ZipArchive.open(await openSource(await x.client.call('save')))
      return /<dataValidations\b[\s\S]*?<\/dataValidations>/.exec(new TextDecoder().decode(await zip.bytes(x.client.info.xlsx!.sheets[0].path)))?.[0] ?? ''
    }
    expect(await rules(a)).toContain(`sqref="AE${R + 3}:AE${R + 6}"><formula1>"a,b,c"</formula1>`)
    expect(await rules(b)).toBe(await rules(a))
    for (const x of [a, b]) x.collab.close()
    for (const x of [a, b]) x.client.destroy()
  })

  test('a filter set by one collaborator hides the same rows for all, also with a cell typed at the same moment', async () => {
    const hub = new CollabHub()
    const mk = async (name: string) => {
      const client = await DocumentClient.open(file('sample.xlsx'), { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(50)
      const transport = new MemoryTransport(hub, () => 0)
      return { client, transport, collab: startCollab(client, { transport, room: 'filtered', user: { name } }) }
    }
    const a = await mk('Ann')
    const b = await mk('Bob')
    await settle([a.collab, b.collab])
    const [J, K] = [30, 31]
    const R = 60
    // a header and four rows, away from the sample's own cells
    const rows = [['n', 'kind'], ['1', 'a'], ['2', 'b'], ['3', 'a'], ['4', 'b']]
    await a.client.call('xlsx.set', 0, rows.flatMap(([n, t], i) => [{ r: R + i, c: J, input: n }, { r: R + i, c: K, input: t }]))
    await settle([a.collab, b.collab])
    /** the sheet's filter as the file says it, and the rows of the table that are hidden */
    const state = async (x: typeof a) => {
      const zip = await ZipArchive.open(await openSource(await x.client.call('save')))
      const xml = new TextDecoder().decode(await zip.bytes(x.client.info.xlsx!.sheets[0].path))
      const hidden = [...xml.matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((m) => Number(m[1]) - 1 - R).filter((r) => r >= 0 && r < 10)
      return { filter: /<autoFilter\b[^>]*?(?:\/>|>[\s\S]*?<\/autoFilter>)/.exec(xml)?.[0] ?? '', hidden }
    }
    const range = { r0: R, c0: J, r1: R + 4, c1: K }
    await a.client.call('xlsx.sheetOp', 0, { op: 'filter', range })
    const res = await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: K, shown: ['a'] })
    expect(res.filtered).toEqual([[2, 2], [4, 4]])
    await settle([a.collab, b.collab])
    const first = await state(a)
    expect(first.hidden).toEqual([2, 4])
    expect(first.filter).toContain('<filterColumn colId="1"><filters><filter val="a"/></filters></filterColumn>')
    expect(await state(b)).toEqual(first)
    // Bob's undo is his own: nothing of Ann's is taken back; Ann's takes the criterion and the rows back, for both
    expect(await b.client.call('xlsx.undo')).toBeNull()
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    expect((await state(a)).hidden).toEqual([])
    expect(await state(b)).toEqual(await state(a))
    // offline, Bob makes row 2 an "a"; Ann's filter, sequenced first, hid it as a "b": it stays hidden, for both
    b.transport.drop()
    await b.client.call('xlsx.set', 0, [{ r: R + 2, c: K, input: 'a' }])
    await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: K, shown: ['a'] })
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    expect((await state(a)).hidden).toEqual([2, 4])
    expect(await state(b)).toEqual(await state(a))
    // the other order: Bob's filter, offline, of the rows as he sees them; Ann's cell is sequenced first
    await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: K, shown: null })
    await settle([a.collab, b.collab])
    b.transport.drop()
    await b.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: J, shown: ['1', '2'] })
    await a.client.call('xlsx.set', 0, [{ r: R + 3, c: J, input: '1' }])
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    expect((await state(a)).hidden).toEqual([3, 4])
    expect(await state(b)).toEqual(await state(a))
    // both filter at the same moment, another column each: the rows both criteria let through are shown
    await b.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: J, shown: null })
    await settle([a.collab, b.collab])
    const now = async (x: typeof a) => (await x.client.call('xlsx.block', 0, R + 1, R + 5)).rows.map((r) => [J, K].map((c) => r.cells.find((x) => x[0] === c)?.[1]).join(''))
    expect(await now(a)).toEqual(['1a', '2a', '1a', '4b'])
    b.transport.drop()
    await b.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: J, shown: ['1', '4'] })
    await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: K, shown: ['a'] })
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    expect((await state(a)).hidden).toEqual([2, 4])
    expect(await state(b)).toEqual(await state(a))
    await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: K, shown: null })
    await settle([a.collab, b.collab])
    // one sorts while the other filters, in either order: the rows shown are those of the criterion
    for (const [x, y] of [[a, b], [b, a]]) {
      await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: J, shown: null })
      await settle([a.collab, b.collab])
      b.transport.drop()
      await x.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { ...range, r0: R + 1 }, col: J, desc: x === a })
      await y.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: J, shown: ['1'] })
      await settle([a.collab])
      b.transport.connect()
      await settle([a.collab, b.collab])
      const cells = await now(a)
      expect((await state(a)).hidden).toEqual([1, 2, 3, 4].filter((i) => !cells[i - 1].startsWith('1')))
      expect(await state(b)).toEqual(await state(a))
      expect(await now(b)).toEqual(cells)
    }
    await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: J, shown: null })
    await a.client.call('xlsx.set', 0, ['1a', '2a', '1a', '4b'].flatMap((t, i) => [{ r: R + 1 + i, c: J, input: t[0] }, { r: R + 1 + i, c: K, input: t[1] }]))
    await settle([a.collab, b.collab])
    // rows inserted above while a filter is set offline: the filter moves, the rows are filtered where they are
    await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: J, shown: null })
    await settle([a.collab, b.collab])
    b.transport.drop()
    await b.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: K, shown: ['b'] })
    await a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: R, n: 1 })
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    const moved = await state(a)
    // (counted from where the table was: its header is one row down, and so are its three "a" rows)
    expect(moved.hidden).toEqual([2, 3, 4])
    expect(moved.filter).toContain(`ref="AE${R + 2}:AF${R + 6}"`)
    expect(await state(b)).toEqual(moved)
    for (const x of [a, b]) x.collab.close()
    for (const x of [a, b]) x.client.destroy()
  })

  /**
   * Two collaborators on a sheet whose "kind" reads a cell of another sheet in its first row; 40,002 rows under the
   * header, "a" and "b" in turn: the 20,001 runs of "b" rows are more than a filter operation says, the rows more
   * than a sort says the order of.
   */
  const MANY = 40_002
  const many = async (room: string) => {
    const grid: (CellSpec | null)[][] = [['kind', 'n'], [{ f: 'Lists!A1', v: 'a' }, 0]]
    for (let i = 1; i < MANY; i++) grid.push([i % 2 ? 'b' : 'a', i])
    const blob = await book({ sheets: [{ name: 'Data', rows: rows(grid) }, { name: 'Lists', rows: rows([['a']]) }] })
    const hub = new CollabHub()
    const mk = async (name: string) => {
      const client = await DocumentClient.open(blob, { worker: false })
      await client.call('xlsx.load', 0)
      await client.call('xlsx.load', 1)
      await sleep(50)
      const transport = new MemoryTransport(hub, () => 0)
      return { client, transport, collab: startCollab(client, { transport, room, user: { name } }) }
    }
    const a = await mk('Ann')
    const b = await mk('Bob')
    await settle([a.collab, b.collab])
    /** the rows of the file (1-based) that are hidden: how many, the first ones; what the first rows show */
    const state = async (x: typeof a) => {
      const zip = await ZipArchive.open(await openSource(await x.client.call('save')))
      const xml = new TextDecoder().decode(await zip.bytes(x.client.info.xlsx!.sheets[0].path))
      const hidden = [...xml.matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((m) => Number(m[1]))
      const top = (await x.client.call('xlsx.block', 0, 1, 6)).rows.map((r) => r.cells.map((c) => c[1]).join(' '))
      return { hidden: hidden.length, first: hidden.slice(0, 3), top }
    }
    const close = () => {
      for (const x of [a, b]) x.collab.close()
      for (const x of [a, b]) x.client.destroy()
    }
    return { a, b, state, close }
  }

  test('a filter that hides more runs of rows than it says hides the same rows for all, also with a cell typed at the same moment, on its sheet or another', async () => {
    const { a, b, state, close } = await many('filter-many')
    const filter = async () => {
      await a.client.call('xlsx.sheetOp', 0, { op: 'filter', range: { r0: 0, c0: 0, r1: MANY, c1: 1 } })
      const res = await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: 0, shown: ['a'] })
      // (the rows are not said: every replica works them out)
      expect(res.filtered).toBeUndefined()
    }
    // Bob, offline, makes the cell "kind" reads on the other sheet a "b"; Ann's filter, sequenced first, is of the rows as they were
    b.transport.drop()
    await b.client.call('xlsx.set', 1, [{ r: 0, c: 0, input: 'b' }])
    await filter()
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    const first = await state(a)
    expect(first.hidden).toBe(MANY / 2)
    expect(first.first).toEqual([3, 5, 7])
    expect(await state(b)).toEqual(first)
    // the other order: Bob's cell (an "a" again) is sequenced first, Ann's filter was made without it
    await a.client.call('xlsx.sheetOp', 0, { op: 'filter', range: null })
    await settle([a.collab, b.collab])
    a.transport.drop()
    await filter()
    await b.client.call('xlsx.set', 1, [{ r: 0, c: 0, input: 'a' }])
    await settle([b.collab])
    a.transport.connect()
    await settle([a.collab, b.collab])
    expect((await state(a)).first).toEqual([3, 5, 7])
    expect(await state(b)).toEqual(await state(a))
    // a cell of the filtered column itself, typed offline while the filter is made
    await a.client.call('xlsx.sheetOp', 0, { op: 'filter', range: null })
    await settle([a.collab, b.collab])
    b.transport.drop()
    await b.client.call('xlsx.set', 0, [{ r: 3, c: 0, input: 'a' }])
    await filter()
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    expect((await state(a)).first).toEqual([3, 5, 7])
    expect(await state(b)).toEqual(await state(a))
    close()
  }, 120_000)

  test('the undo of a filter and a fill that leaves out more runs of rows than a filter says: the same cells for all', async () => {
    for (const undoFirst of [false, true]) {
      const { a, b, close } = await many(`filter-undone-${undoFirst}`)
      await a.client.call('xlsx.sheetOp', 0, { op: 'filter', range: { r0: 0, c0: 0, r1: MANY, c1: 1 } })
      await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: 0, shown: ['a'] })
      await settle([a.collab, b.collab])
      const undo = () => a.client.call('xlsx.undo')
      const fill = () => b.client.call('xlsx.sheetOp', 0, { op: 'fill', range: { r0: 2, c0: 1, r1: MANY, c1: 1 }, dir: 'down' })
      a.transport.drop()
      b.transport.drop()
      await undo()
      await fill()
      const [x, y] = undoFirst ? [a, b] : [b, a]
      x.transport.connect()
      await settle([x.collab])
      y.transport.connect()
      await settle([a.collab, b.collab])
      const top = async (s: typeof a) => (await s.client.call('xlsx.block', 0, 1, 9)).rows.map((r) => r.cells.find((c) => c[0] === 1)?.[1])
      expect(await top(b)).toEqual(await top(a))
      close()
    }
  }, 60_000)

  test('a replacement that finds nothing in the rows shown, with more runs of rows hidden than a filter says, replaces nothing elsewhere either', async () => {
    const { a, b, state, close } = await many('filter-idle')
    await a.client.call('xlsx.sheetOp', 0, { op: 'filter', range: { r0: 0, c0: 0, r1: MANY, c1: 1 } })
    await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: 0, shown: ['a'] })
    await settle([a.collab, b.collab])
    a.transport.drop()
    // (12345 is in a row of "b")
    expect(await a.client.call('xlsx.replace', 0, '12345', 'gone', { whole: true })).toBeNull()
    await b.client.call('xlsx.sheetOp', 0, { op: 'filter', range: null })
    await settle([b.collab])
    a.transport.connect()
    await settle([a.collab, b.collab])
    for (const x of [a, b]) expect(await x.client.call('xlsx.find', 0, 'gone')).toEqual([])
    expect(await state(b)).toEqual(await state(a))
    close()
  }, 60_000)

  test('a sort of more rows than it says the order of gives the same rows for all, also with a cell of another sheet typed at the same moment', async () => {
    const { a, b, state, close } = await many('sort-many')
    // Bob, offline, makes the cell "kind" reads a "b"; Ann sorts by "kind", A → Z: her first row stays first
    b.transport.drop()
    await b.client.call('xlsx.set', 1, [{ r: 0, c: 0, input: 'b' }])
    const res = await a.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 1, c0: 0, r1: MANY, c1: 1 }, col: 0 })
    expect(res.sorted).toBeUndefined()
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    const top = (await state(a)).top
    expect(top.map((t) => t.split(' ')[1])).toEqual(['0', '2', '4', '6', '8'])
    expect((await state(b)).top).toEqual(top)
    close()
  }, 120_000)
})

describe('collab xlsx: a fill and rows added or taken above it', () => {
  const COL = 20
  const col = async (c: DocumentClient, from: number, to: number) => {
    const out: string[] = []
    for (let r = from; r <= to; r++) out.push(String((await c.call('xlsx.cell', 0, r, COL))?.value ?? ''))
    return out.join(',')
  }

  for (const mode of ['series', 'auto', 'copy'] as const) {
    for (const other of ['deleteRows', 'insertRows'] as const) {
      test(`a ${mode} fill while the other editor ${other} above it fills the same cells for all`, async () => {
        const hub = new CollabHub()
        // Ann's messages arrive late: Bob's rows are ordered first, and her fill is moved by them
        const a = await open(hub, 'Ann', () => 40)
        const b = await open(hub, 'Bob', () => 0)
        await settle([a.collab, b.collab])
        await a.client.call('xlsx.set', 0, [{ r: 30, c: COL, input: '10' }, { r: 31, c: COL, input: '20' }])
        await settle([a.collab, b.collab])
        expect(await col(b.client, 30, 31)).toBe('10,20')

        const src = { r0: 30, c0: COL, r1: 31, c1: COL }
        const range = { r0: 30, c0: COL, r1: 36, c1: COL }
        const fill = a.client.call('xlsx.sheetOp', 0, mode !== 'copy' ? { op: 'fill', range, dir: 'down', mode, src } : { op: 'fill', range: { ...range, r0: 31 }, dir: 'down' })
        const rows = b.client.call('xlsx.sheetOp', 0, { op: other, at: 2, n: 5 })
        // (a failed replay is logged by the session, not thrown: the cells say whether the fill arrived)
        await Promise.all([fill, rows])
        await settle([a.collab, b.collab])
        const d = other === 'deleteRows' ? -5 : 5
        const ann = await col(a.client, 30 + d - 6, 36 + d + 2)
        expect(await col(b.client, 30 + d - 6, 36 + d + 2)).toBe(ann)
        // the cells that held 10 and 20 moved with the rows; the fill goes on below them
        expect(ann).toBe(mode !== 'copy' ? ',,,,,,10,20,30,40,50,60,70,,' : ',,,,,,10,20,20,20,20,20,20,,')
        for (const x of [a, b]) {
          x.collab.close()
          x.client.destroy()
        }
      }, 30_000)
    }
  }

  const sheetOp = (op: SheetOp): XOp => ({ t: 'sheet', id: 'x', sheet: 's', op })
  const rowsOp = (op: 'insertRows' | 'deleteRows', at: number, n: number): XOp => ({ t: 'sheet', id: 'p', sheet: 's', op: { op, at, n } })
  const series = (range: Range, src: Range, mode: 'series' | 'auto' = 'series'): SheetOp => ({ op: 'fill', range, dir: 'down', mode, src })
  const R = (r0: number, r1: number): Range => ({ r0, c0: 0, r1, c1: 0 })
  const after = (op: SheetOp, prior: XOp) => (transformX(sheetOp(op), prior) as { op: SheetOp } | null)?.op ?? null

  test('the source of a series fill moves with the rows, as its range does', () => {
    expect(after(series(R(10, 16), R(10, 11)), rowsOp('insertRows', 2, 5))).toEqual(series(R(15, 21), R(15, 16)))
    expect(after(series(R(10, 16), R(10, 11)), rowsOp('deleteRows', 2, 5))).toEqual(series(R(5, 11), R(5, 6)))
    // rows inserted between the source and the end: the range grows, the source stays where it is
    expect(after(series(R(10, 16), R(10, 11)), rowsOp('insertRows', 13, 3))).toEqual(series(R(10, 19), R(10, 11)))
    // a fill without a source (a copy) and one without the mode are moved as before
    expect(after({ op: 'fill', range: R(10, 16), dir: 'down' }, rowsOp('insertRows', 2, 5))).toEqual({ op: 'fill', range: R(15, 21), dir: 'down' })
  })

  test('an automatic fill is moved, and loses its source, as a series fill does', () => {
    const auto = (range: Range, src: Range) => series(range, src, 'auto')
    expect(after(auto(R(10, 16), R(10, 11)), rowsOp('insertRows', 2, 5))).toEqual(auto(R(15, 21), R(15, 16)))
    expect(after(auto(R(10, 16), R(10, 11)), rowsOp('deleteRows', 2, 5))).toEqual(auto(R(5, 11), R(5, 6)))
    expect(after(auto(R(10, 16), R(10, 11)), rowsOp('insertRows', 13, 3))).toEqual(auto(R(10, 19), R(10, 11)))
    expect(after(auto(R(10, 16), R(10, 11)), rowsOp('deleteRows', 8, 5))).toBeNull()
    expect(after(auto(R(10, 16), R(10, 11)), rowsOp('deleteRows', 5, 20))).toBeNull()
    expect(after(auto(R(10, 16), R(10, 12)), rowsOp('deleteRows', 11, 2))).toEqual(auto(R(10, 14), R(10, 10)))
  })

  test('the other mode picked from the tag is one undo step for the editor, and the other editor keeps its own edits', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bob', () => 0)
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.set', 0, [{ r: 30, c: COL, input: '1' }, { r: 31, c: COL, input: '2' }])
    await settle([a.collab, b.collab])
    const range = { r0: 30, c0: COL, r1: 34, c1: COL }
    // the drag (two numbers: continued), then "Copy cells" from the tag: the fill is undone, a plain fill made
    await a.client.call('xlsx.sheetOp', 0, { op: 'fill', range, dir: 'down', mode: 'auto', src: { r0: 30, c0: COL, r1: 31, c1: COL } })
    await settle([a.collab, b.collab])
    expect(await col(b.client, 30, 34)).toBe('1,2,3,4,5')
    // Bob types elsewhere meanwhile
    await b.client.call('xlsx.set', 0, [{ r: 40, c: COL, input: 'bob' }])
    await a.client.call('xlsx.undo')
    await a.client.call('xlsx.sheetOp', 0, { op: 'fill', range: { ...range, r0: 31 }, dir: 'down' })
    await settle([a.collab, b.collab])
    expect(await col(a.client, 30, 34)).toBe('1,2,2,2,2')
    expect(getLocalHistory(a.client)).toEqual({ undo: 2, redo: 0 })
    // one Undo: the cells are as they were before the drag, Bob's cell stays, and both replicas agree
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    expect(await col(a.client, 30, 34)).toBe('1,2,,,')
    expect(await col(b.client, 30, 34)).toBe('1,2,,,')
    expect(await col(a.client, 40, 40)).toBe('bob')
    expect(await col(b.client, 40, 40)).toBe('bob')
    expect(await dump(a.client)).toBe(await dump(b.client))
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)

  test('a series fill loses its source: the rows taken, or its range: dropped', () => {
    // every source row deleted, the rest of the range is not: nothing is left to continue
    expect(after(series(R(10, 16), R(10, 11)), rowsOp('deleteRows', 8, 5))).toBeNull()
    // the range gone with it
    expect(after(series(R(10, 16), R(10, 11)), rowsOp('deleteRows', 5, 20))).toBeNull()
    // a source cut short keeps what is left of it
    expect(after(series(R(10, 16), R(10, 12)), rowsOp('deleteRows', 11, 2))).toEqual(series(R(10, 14), R(10, 10)))
  })
})

describe('collab xlsx: a new session on the same workbook', () => {
  test('a session started again (another user name, another address) goes on from the last one: nothing is applied twice', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 1)
    const b = await open(hub, 'Bob', () => 1)
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.set', 0, [{ r: 11, c: 9, input: '1' }])
    await b.client.call('xlsx.set', 0, [{ r: 11, c: 10, input: '=J12+1' }])
    // a row put in by Bob: applied again over the workbook that has it, every row below moved down twice
    await b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 2, n: 1 })
    await settle([a.collab, b.collab])
    // what a host does when the name of its user changes: the session closed, a new one started on the same client
    a.collab.close()
    const again = startCollab(a.client, { transport: new MemoryTransport(hub, () => 1), room: 'x', user: { name: 'Ann B.' } })
    await settle([again, b.collab])
    await a.client.call('xlsx.set', 0, [{ r: 13, c: 9, input: 'after' }])
    await settle([again, b.collab])
    expect(again.status).toBe('live')
    expect(await dump(a.client)).toBe(await dump(b.client))
    expect((await a.client.call('xlsx.cell', 0, 12, 9))?.value).toBe('1')
    expect((await b.client.call('xlsx.cell', 0, 13, 9))?.value).toBe('after')
    again.close()
    b.collab.close()
  })

  test('a session for another shared document on a workbook that holds the changes of one is refused', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    await settle([a.collab])
    await a.client.call('xlsx.set', 0, [{ r: 11, c: 9, input: 'in x' }])
    await settle([a.collab])
    a.collab.close()
    const other = startCollab(a.client, { transport: new MemoryTransport(hub, () => 0), room: 'y', user: { name: 'Ann' } })
    await other.session.idle()
    await sleep(20)
    expect(other.status).toBe('error')
    expect(other.session.error).toContain('reopen it')
    // no edit goes through it
    expect(await a.client.call('xlsx.set', 0, [{ r: 11, c: 9, input: 'no' }]).then(() => 'went', (e: Error) => e.message)).toContain('reopen it')
    other.close()
  })
})

describe('collab xlsx: cells cut and pasted take what says where they are, on every copy', () => {
  const CF = (sqref: string) => `<conditionalFormatting sqref="${sqref}"><cfRule type="expression" priority="1"><formula>${sqref.split(':')[0]}&gt;0</formula></cfRule></conditionalFormatting>`
  const workbook = () =>
    book({
      sheets: [
        {
          name: 'Data',
          rows: rows([[1, 30, 'b'], [2, 20, 'a'], [{ f: 'SUM(Vals)', v: 3 }, 10, 'c']]),
          tail:
            CF('A1:A2') +
            '<dataValidations count="1"><dataValidation type="list" sqref="A1:A2"><formula1>"1,2"</formula1></dataValidation></dataValidations>' +
            '<hyperlinks><hyperlink ref="A1" location="Data!B1"/><hyperlink ref="C1" location="Data!C1"/><hyperlink ref="C3" location="Data!A1"/></hyperlinks>',
        },
        { name: 'Other', rows: rows([[1]]), tail: CF('A1') },
      ],
      names: '<definedName name="Vals">Data!$A$1:$A$2</definedName>',
    })

  const join = async (hub: CollabHub, name: string, latency: number) => {
    const client = await DocumentClient.open(await workbook(), { worker: false })
    await client.call('xlsx.load', 0)
    await client.call('xlsx.load', 1)
    await sleep(30)
    const transport = new MemoryTransport(hub, () => latency)
    return { client, transport, collab: startCollab(client, { transport, room: 'moved', user: { name } }) }
  }
  type Copy = Awaited<ReturnType<typeof join>>
  /** what the saved file says of the things that say where cells are */
  const saved = async (client: DocumentClient) => {
    const zip = await ZipArchive.open(await openSource(await client.call('save')))
    const text = async (p: string) => new TextDecoder().decode(await zip.bytes(p))
    const sheets = await Promise.all(client.info.xlsx!.sheets.map((s) => text(s.path)))
    const names = /<definedNames>.*<\/definedNames>/.exec(await text('xl/workbook.xml'))?.[0] ?? ''
    return { names, sheets: sheets.map((x) => x.slice(x.indexOf('</sheetData>'))), cells: sheets.map((x) => x.slice(x.indexOf('<sheetData'), x.indexOf('</sheetData>'))) }
  }
  const cut = async (x: Copy, from: Range, to: { r: number; c: number }) => {
    const clip = await x.client.call('xlsx.copy', 0, from)
    await x.client.call('xlsx.sheetOp', 0, { op: 'clear', range: from })
    await x.client.call('xlsx.sheetOp', 0, {
      op: 'paste', range: { r0: to.r, c0: to.c, r1: to.r + from.r1 - from.r0, c1: to.c + from.c1 - from.c0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: from.r0, c0: from.c0 }, moved: true,
    })
  }
  const note = (x: Copy, r: number, c: number) => {
    const id = '{33333333-3333-3333-3333-333333333333}'
    return x.client.call('comments.set', id, { id, author: { name: 'Ann' }, time: '', text: 'note', at: { sheet: x.client.info.xlsx!.sheets[0].path, r, c } })
  }
  const others: Record<string, (b: Copy) => Promise<unknown>> = {
    'a sort of other cells with links': (b) => b.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 0, c0: 1, r1: 2, c1: 2 }, col: 1 }),
    'a validation put on other cells': (b) => b.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 5, c0: 0, r1: 6, c1: 0 }, rule: { values: ['x'] } }),
    'a comment on a cell cut': (b) => note(b, 0, 0),
    'a formula typed that reads a cell cut': (b) => b.client.call('xlsx.set', 1, [{ r: 3, c: 0, input: '=Data!A2*10' }]),
    'rows inserted above': (b) => b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 }),
    'the sheet renamed': (b) => b.client.call('xlsx.bookOp', { op: 'rename', index: 0, name: 'Numbers' }),
    'a sheet deleted': (b) => b.client.call('xlsx.bookOp', { op: 'delete', index: 1 }),
  }

  for (const [what, other] of Object.entries({
    'rows inserted among the cells cut': (b: Copy) => b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 1, n: 1 }),
    'the cells cut sorted': (b: Copy) => b.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 0, c0: 0, r1: 1, c1: 2 }, col: 1 }),
  }))
    test(`${what} before the cut arrives: it is a paste and no move, on every copy`, async () => {
      const hub = new CollabHub()
      const a = await join(hub, 'Ann', 0)
      const b = await join(hub, 'Bob', 0)
      await settle([a.collab, b.collab])
      a.transport.drop()
      await cut(a, { r0: 0, c0: 0, r1: 1, c1: 0 }, { r: 0, c: 4 })
      await other(b)
      await settle([b.collab])
      a.transport.connect()
      await settle([a.collab, b.collab])
      const state = await saved(a.client)
      expect(await saved(b.client)).toEqual(state)
      // the name did not go to where the cells were pasted
      expect(state.names).not.toContain('$E$')
    })

  // Ann cuts A1:A2 (A2 reads A1, among the cells cut, and B1, outside) while Bob puts a row in: the paste comes after it
  for (const [what, at, sheet, expected] of [
    ['among the cells cut: the cells go in as cut', 1, 0, ['E1*2+B1', '']],
    ['above them: the move goes on', 0, 0, ['', 'E2*2+B2']],
    ['among the cells cut, pasted on another sheet', 1, 1, ['E1*2+Data!B1', '']],
    ['above them, pasted on another sheet', 0, 1, ['E1*2+Data!B2', '']],
  ] as const)
    test(`#244: rows inserted ${what}`, async () => {
      const hub = new CollabHub()
      const a = await join(hub, 'Ann', 0)
      const b = await join(hub, 'Bob', 0)
      await settle([a.collab, b.collab])
      await a.client.call('xlsx.set', 0, [{ r: 1, c: 0, input: '=A1*2+B1' }])
      await settle([a.collab, b.collab])
      a.transport.drop()
      const from = { r0: 0, c0: 0, r1: 1, c1: 0 }
      const clip = await a.client.call('xlsx.copy', 0, from)
      await a.client.call('xlsx.sheetOp', 0, { op: 'clear', range: from })
      await a.client.call('xlsx.sheetOp', sheet, { op: 'paste', range: { r0: 0, c0: 4, r1: 1, c1: 4 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true })
      const waiting = b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at, n: 1 })
      await waiting
      await settle([b.collab])
      a.transport.connect()
      await settle([a.collab, b.collab])
      expect(await saved(b.client)).toEqual(await saved(a.client))
      for (const x of [a, b]) {
        // (the formulas of E2 and E3)
        const f = async (r: number) => ((await x.client.call('xlsx.cell', sheet, r, 4))?.formula ?? '').replace(/^=/, '')
        expect([await f(1), await f(2)]).toEqual([...expected])
      }
      for (const x of [a, b]) {
        x.collab.close()
        x.client.destroy()
      }
    })

  for (const [what, other] of Object.entries(others))
    for (const cutFirst of [true, false])
      test(`${what}, ${cutFirst ? 'after' : 'before'} the cut in the room's order: the copies save the same`, async () => {
        const hub = new CollabHub()
        const a = await join(hub, 'Ann', 0)
        const b = await join(hub, 'Bob', 0)
        await settle([a.collab, b.collab])
        const [late, early] = cutFirst ? [b, a] : [a, b]
        const act = (x: Copy) => (x === a ? cut(a, { r0: 0, c0: 0, r1: 1, c1: 0 }, { r: 0, c: 4 }) : other(b))
        late.transport.drop()
        // (rows, columns and sheets wait for the hub: asked for while away, done once back)
        const waiting = act(late)
        if (!(late === b && /rows|renamed|deleted/.test(what))) await waiting
        await act(early)
        await settle([early.collab])
        late.transport.connect()
        await waiting
        await settle([a.collab, b.collab])
        const state = await saved(a.client)
        expect(await saved(b.client)).toEqual(state)
        // the move is in it, whatever came between
        expect(state.names).toMatch(/\$E\$[12]:\$E\$[23]/)
        if (what !== 'a sheet deleted') expect(state.sheets[0]).toMatch(/<conditionalFormatting sqref="E[12]:E[23]">/)
        await a.client.call('xlsx.undo')
        await settle([a.collab, b.collab])
        expect(await saved(b.client)).toEqual(await saved(a.client))
        for (const x of [a, b]) {
          x.collab.close()
          x.client.destroy()
        }
      }, 30_000)

  test('a copy that opened the saved file takes a cut, a sort and their undo as the copy that made them', async () => {
    const a = await DocumentClient.open(await workbook(), { worker: false })
    await a.call('xlsx.load', 0)
    await a.call('xlsx.load', 1)
    await sleep(30)
    const [one, two] = a.info.xlsx!.sheets.map((s) => s.path)
    const apply = async (x: DocumentClient, op: object, kind: 'local' | 'remote') => x.direct('collab.xlsx.apply', op as never, kind)
    const clip = await a.call('xlsx.copy', 0, { r0: 0, c0: 0, r1: 1, c1: 0 })
    await apply(a, { t: 'sheet', id: '1:1', sheet: one, op: { op: 'clear', range: clip.range } }, 'local')
    // to the other sheet
    await apply(a, { t: 'sheet', id: '1:2', sheet: two, op: { op: 'paste', range: { r0: 2, c0: 2, r1: 3, c1: 2 }, cells: clip.cells, from: { sheet: one, r0: 0, c0: 0 }, moved: true, styles: {} } }, 'local')
    await apply(a, { t: 'sheet', id: '1:3', sheet: one, op: { op: 'sort', range: { r0: 0, c0: 1, r1: 2, c1: 2 }, col: 1, order: [2, 1, 0] } }, 'local')
    const b = await DocumentClient.open(await a.call('save'), { worker: false })
    await b.call('xlsx.load', 0)
    await b.call('xlsx.load', 1)
    await sleep(30)
    expect(await saved(b)).toEqual(await saved(a))
    for (const [id, target, which] of [['1:4', '1:3', 'prev'], ['1:5', '1:2', 'prev'], ['1:6', '1:2', 'next'], ['1:7', '1:2', 'prev']] as const) {
      const op = { t: 'revert', id, target, which } as { t: 'revert'; rec?: unknown }
      // (what goes to the room: the operation with what it takes back said in it)
      await apply(a, op, 'local').then((r) => (op.rec = (r as { carried?: { rec?: unknown } }).carried?.rec))
      expect(op.rec).toBeDefined()
      await apply(b, JSON.parse(JSON.stringify(op)), 'remote')
      expect(await saved(b)).toEqual(await saved(a))
    }
    const end = await saved(a)
    expect(end.names).toContain('Data!$A$1:$A$2')
    expect(end.sheets[0]).toContain('<conditionalFormatting sqref="A1:A2">')
    // (the clearing, which is not taken back, took the link of A1 with the content)
    expect(end.sheets[0]).not.toContain('<hyperlink ref="A1"')
    expect(end.sheets[0]).toContain('<hyperlink ref="C3" location="Data!A1"/>')
    expect(end.sheets[1]).not.toContain('sqref="C3:C4"')
    a.destroy()
    b.destroy()
  }, 30_000)
})

describe('collab xlsx: an insert undone before the room has ordered it', () => {
  type Step = SheetOp | { put: string; r: number } | { paste: string[]; r: number } | 'undo' | 'redo' | 'settle' | 'away' | 'back' | { bob: SheetOp } | { bobPuts: string; r: number } | { bobDoes: (c: DocumentClient) => Promise<unknown> }
  const add = (at: number, n = 1): SheetOp => ({ op: 'insertRows', at, n })
  const del = (at: number, n = 1): SheetOp => ({ op: 'deleteRows', at, n })

  /** column A holds 1 to 5: what Ann's steps, none waiting for the one before, leave in it (and Bob's) */
  async function column(steps: Step[], axis: 'row' | 'col' = 'row', file?: Blob) {
    const hub = new CollabHub()
    const wb = file ?? await book({ sheets: [{ name: 'S', rows: rows(axis === 'row' ? [[1], [2], [3], [4], [5]] : [[1, 2, 3, 4, 5]]) }] })
    const join = async (name: string) => {
      const client = await DocumentClient.open(wb, { worker: false })
      await client.call('xlsx.load', 0)
      const transport = new MemoryTransport(hub, () => 0)
      return { client, transport, collab: startCollab(client, { transport, room: 'u', user: { name } }) }
    }
    const [a, b] = [await join('Ann'), await join('Bob')]
    const both = [a.collab, b.collab]
    await settle(both)
    let asked: Promise<unknown>[] = []
    /** what an undo or a redo was refused for */
    const said: string[] = []
    for (const s of steps) {
      if (s === 'undo' || s === 'redo') asked.push(a.client.call(`xlsx.${s}`).catch((e: Error) => said.push(e.message)))
      else if (s === 'settle') {
        await Promise.all(asked)
        asked = []
        await settle(both)
      } else if (s === 'away' || s === 'back') {
        await sleep(30)
        if (s === 'away') a.transport.drop()
        else a.transport.connect()
      } else if ('bobDoes' in s) asked.push(s.bobDoes(b.client))
      else if ('bobPuts' in s) asked.push(b.client.call('xlsx.set', 0, [{ r: axis === 'row' ? s.r : 0, c: axis === 'row' ? 0 : s.r, input: s.bobPuts }]))
      else if ('bob' in s) asked.push(b.client.call('xlsx.sheetOp', 0, s.bob))
      else if ('put' in s) asked.push(a.client.call('xlsx.set', 0, [{ r: s.r, c: 0, input: s.put }]))
      else if ('paste' in s) asked.push(a.client.call('xlsx.set', 0, s.paste.map((input, i) => ({ r: s.r + i, c: 0, input }))))
      else asked.push(a.client.call('xlsx.sheetOp', 0, s))
    }
    await Promise.all(asked)
    await settle(both)
    const read = async (x: DocumentClient) => {
      const cells = await Promise.all(Array.from({ length: 10 }, (_, i) => x.call('xlsx.cell', 0, axis === 'row' ? i : 0, axis === 'row' ? 0 : i)))
      return cells.map((c) => c?.value || '_').join('').replace(/_+$/, '')
    }
    const [mine, theirs] = [await read(a.client), await read(b.client)]
    const history = getLocalHistory(a.client)
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
    expect(theirs).toBe(mine)
    return { column: mine, history, said }
  }

  for (const [what, steps, expected] of [
    ['undone at once', [add(2), 'undo'], '12345'],
    ['undone and redone', [add(2), 'undo', 'redo'], '12_345'],
    ['undone, redone, undone', [add(2), 'undo', 'redo', 'undo'], '12345'],
    ['two, the last undone', [add(2), add(4), 'undo'], '12_345'],
    ['two, both undone', [add(2), add(4), 'undo', 'undo'], '12345'],
    ['two at once, undone once they are there', [add(2), add(4), 'settle', 'undo'], '12_345'],
    ['three at one place, two undone, one redone', [add(0), add(0), add(0), 'undo', 'undo', 'redo'], '__12345'],
    ['undone, then typing below', [add(2), 'undo', { put: 'x', r: 3 }], '123x5'],
    ['undone, then a block over its place', [add(2), 'undo', { paste: ['p', 'q'], r: 1 }], '1pq45'],
    ['undone, then a sort of all', [add(2), 'undo', { op: 'sort', range: { r0: 0, c0: 0, r1: 4, c1: 0 }, col: 0, desc: true }], '54321'],
    ['two, both undone at once and redone one by one', [add(1), 'settle', add(4), 'undo', 'undo', 'settle', 'redo', 'settle', 'redo'], '1_23_45'],
    ['one of two undone, redone, both undone at once, both redone at once', [add(1), 'settle', add(4), 'settle', 'undo', 'redo', 'undo', 'undo', 'settle', 'redo', 'redo'], '1_23_45'],
    ['undone, then another insert', [add(2), 'undo', add(0)], '_12345'],
    ['there already: undone, redone, undone at once', [add(2), 'settle', 'undo', 'redo', 'undo'], '12345'],
    ['undone while away, Bob inserts above', ['away', add(2), 'undo', { bob: add(0) }, 'back'], '_12345'],
    ['undone while away, Bob deletes the row below', ['away', add(2), 'undo', { bob: del(2) }, 'back'], '1245'],
    ['two while away, one undone, Bob deletes the first row', ['away', add(2), add(4), 'undo', { bob: del(0) }, 'back'], '2_345'],
    ['there already, undone while away, Bob deletes the same row', [add(2), 'settle', 'away', 'undo', { bob: del(2) }, 'back'], '12345'],
    ['there already, undone and redone while away, Bob inserts above', [add(2), 'settle', 'away', 'undo', 'redo', { bob: add(0) }, 'back'], '_12_345'],
  ] as [string, Step[], string][])
    test(`${what}: no row but the inserted ones goes`, async () => {
      expect((await column(steps)).column).toBe(expected)
    })

  test('what is typed while an insert waits goes to its row, also when Bob inserts at the same place first', async () => {
    expect((await column(['away', add(1, 2), { put: 'x', r: 2 }, { bob: add(1) }, 'back'])).column).toBe('1___2x45')
  })

  test('columns alike, and the history says what is left to undo', async () => {
    expect(await column([{ op: 'insertCols', at: 1, n: 2 }, 'undo'], 'col')).toEqual({ column: '12345', history: { undo: 0, redo: 1 }, said: [] })
    expect(await column([add(2), 'undo', 'redo'])).toEqual({ column: '12_345', history: { undo: 1, redo: 0 }, said: [] })
  })

  // #528: Undo deleted the inserted rows with what had been entered in them since
  const all: SheetOp = { op: 'sort', range: { r0: 0, c0: 0, r1: 5, c1: 0 }, col: 0, desc: true }
  const comment = (r: number) => (c: DocumentClient) => c.call('comments.set', 'c1', { id: 'c1', author: { name: 'Bob' }, time: '2026-01-01T00:00:00Z', text: 'why?', at: { sheet: c.info.xlsx!.sheets[0].path, r, c: 3 } })
  for (const [what, steps, expected, undo, redo] of [
    ['typed by someone else', [add(2), 'settle', { bobPuts: 'x', r: 2 }, 'settle', 'undo'], '12x345', 0],
    ['typed in one of two rows', [add(2, 2), 'settle', { bobPuts: 'x', r: 3 }, 'settle', 'undo'], '12_x345', 0],
    ['a formula with an empty result', [add(2), 'settle', { bobPuts: '=""', r: 2 }, 'settle', 'undo'], '12_345', 0],
    ['a comment', [add(2), 'settle', { bobDoes: comment(2) }, 'settle', 'undo'], '12_345', 0],
    ['the next undo is of what was done before', [add(0), 'settle', add(3), 'settle', { bobPuts: 'x', r: 3 }, 'settle', 'undo', 'settle', 'undo'], '12x345', 0, 1],
    ['the rows moved since', [add(2), 'settle', { bob: add(0) }, 'settle', { bobPuts: 'x', r: 3 }, 'settle', 'undo'], '_12x345', 0],
    ['typed by someone else while the undo waited for a connection', [add(2), 'settle', 'away', 'undo', { bobPuts: 'x', r: 2 }, 'back'], '12x345', 0],
    ['typed after another change made meanwhile', [add(2), 'settle', 'away', 'undo', { bob: add(0) }, 'away', { bobPuts: 'x', r: 3 }, 'back'], '_12x345', 0],
    ['typed by someone else, and by us elsewhere before the room has said so', [add(2), 'settle', 'away', 'undo', { bobPuts: 'x', r: 2 }, 'back', { put: 'z', r: 7 }], '12x345_z', 1],
    ['undone before the room has said so', [add(2), 'settle', 'away', { bobPuts: 'x', r: 2 }, 'back', 'undo'], '12x345', 0],
    ['typed by us while the undo waited', [add(2), 'settle', 'away', 'undo', { put: 'x', r: 2 }, 'back'], '12x345', 1],
    ['undone and redone while away', [add(2), 'settle', 'away', 'undo', 'redo', { bobPuts: 'x', r: 2 }, 'back'], '12x345', 0],
    ['what we did after the undo is made all the same', [add(2), 'settle', 'away', 'undo', add(0), { put: 'y', r: 5 }, { bobPuts: 'x', r: 2 }, 'back'], '_12x34y', 2],
  ] as [string, Step[], string, number, number?][])
    test(`inserted rows stay with what was entered in them since: ${what}`, async () => {
      const got = await column(steps)
      expect(got).toEqual({ column: expected, said: [INSERT_KEPT], history: { undo, redo: redo ?? 0 } })
    })

  for (const [what, steps, expected] of [
    ['typed and taken out again', [add(2), 'settle', { bobPuts: 'x', r: 2 }, 'settle', { bobPuts: '', r: 2 }, 'settle', 'undo'], '12345'],
    ['a fill only', [add(2), 'settle', { bobDoes: (c) => c.call('xlsx.format', 0, { r0: 2, c0: 0, r1: 2, c1: 3 }, { fill: '#ff0000' }) }, 'settle', 'undo'], '12345'],
    ['a value a formula above spills there', [add(5, 2), 'settle', { bobDoes: (c) => c.call('xlsx.set', 0, [{ r: 4, c: 1, input: '=SEQUENCE(3)' }]) }, 'settle', 'undo'], '12345'],
    ['typed next to them', [add(2), 'settle', { bobPuts: 'x', r: 1 }, { bobPuts: 'y', r: 3 }, 'settle', 'undo'], '1xy45'],
  ] as [string, Step[], string][])
    test(`inserted rows go when nothing entered is in them: ${what}`, async () => {
      expect(await column(steps)).toEqual({ column: expected, history: { undo: 0, redo: 1 }, said: [] })
    })

  // #432: what was done in the inserted rows is still in the history after rows go in above, and goes first
  // (its redo has nothing left with the rows gone; it lies under the insert's, and is counted until it comes up)
  for (const [what, done] of [['a sort', all], ['a typed value', { put: 'x', r: 2 }]] as [string, Step][])
    test(`inserted rows go once what we put in them is undone, rows inserted above since: ${what}`, async () => {
      expect(await column([add(2), 'settle', done, 'settle', { bob: add(0) }, 'settle', 'undo', 'settle', 'undo'])).toEqual({ column: '_12345', history: { undo: 0, redo: 2 }, said: [] })
    })

  /** a room where Ann has inserted a row after the first two, and `read`s column A */
  async function inserted() {
    const hub = new CollabHub()
    const wb = await book({ sheets: [{ name: 'S', rows: rows([[1], [2], [3], [4], [5]]) }] })
    const join = async (name: string) => {
      const client = await DocumentClient.open(wb, { worker: false })
      await client.call('xlsx.load', 0)
      const transport = new MemoryTransport(hub, () => 0)
      const start = () => startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'u', user: { name } })
      return { client, transport, start, collab: startCollab(client, { transport, room: 'u', user: { name } }) }
    }
    const [a, b] = [await join('Ann'), await join('Bob')]
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.sheetOp', 0, add(2))
    await settle([a.collab, b.collab])
    const read = async (x: DocumentClient) => (await Promise.all(Array.from({ length: 8 }, (_, r) => x.call('xlsx.cell', 0, r, 0)))).map((c) => c?.value || '_').join('').replace(/_+$/, '')
    return { a, b, read }
  }

  test('an undo that waits is still asked about in the session that takes over', async () => {
    const { a, b, read } = await inserted()
    a.transport.drop()
    const undo = a.client.call('xlsx.undo').catch((e: Error) => e.message)
    await sleep(30)
    a.collab.close()
    expect(await undo).toBe('Collaboration closed')
    await b.client.call('xlsx.set', 0, [{ r: 2, c: 0, input: 'x' }])
    await settle([b.collab])
    const again = a.start()
    await settle([again, b.collab])
    expect([await read(a.client), await read(b.client)]).toEqual(['12x345', '12x345'])
    for (const x of [again, b.collab]) x.close()
    for (const x of [a, b]) x.client.destroy()
  })

  test('an undo that waits is asked about once all is there, also when the connection breaks again while it catches up', async () => {
    const { a, b, read } = await inserted()
    const bob = async (r: number, input: string) => {
      await b.client.call('xlsx.set', 0, [{ r, c: 0, input }])
      await settle([b.collab])
    }
    a.transport.drop()
    const undo = a.client.call('xlsx.undo').catch((e: Error) => e.message)
    await bob(7, 'y')
    const direct = a.client.direct.bind(a.client) as (...args: unknown[]) => Promise<unknown>
    let broke = false
    ;(a.client as { direct: unknown }).direct = async (...args: unknown[]) => {
      if (args[0] === 'collab.xlsx.apply' && args[2] === 'remote' && !broke) {
        broke = true
        a.transport.drop()
        await bob(2, 'x')
        a.transport.connect()
        await sleep(0)
      }
      return direct(...args)
    }
    a.transport.connect()
    expect(await undo).toBe(INSERT_KEPT)
    await settle([a.collab, b.collab])
    expect([await read(a.client), await read(b.client)]).toEqual(['12x345_y', '12x345_y'])
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  })

  test('an undo that failed before it was sent can be asked for again', async () => {
    const { a, b, read } = await inserted()
    const { client } = a
    const direct = client.direct.bind(client) as (...args: unknown[]) => Promise<unknown>
    let asked = 0
    ;(client as { direct: unknown }).direct = (...args: unknown[]) => (args[0] === 'collab.xlsx.holds' && ++asked === 2 ? Promise.reject(new Error('worker gone')) : direct(...args))
    await expect(client.call('xlsx.undo')).rejects.toThrow('worker gone')
    expect(getLocalHistory(client)).toEqual({ undo: 1, redo: 0 })
    await client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    expect([await read(client), await read(b.client)]).toEqual(['12345', '12345'])
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  })

  test('inserted columns alike: the name a table gives its new column is nobody\'s, another one is', async () => {
    const cols: Step = { op: 'insertCols', at: 1, n: 1 }
    expect(await column([cols, 'settle', { bobPuts: 'x', r: 1 }, 'settle', 'undo'], 'col')).toEqual({ column: '1x2345', history: { undo: 0, redo: 0 }, said: [INSERT_KEPT] })
    const table = await book({
      sheets: [{ name: 'S', rows: rows([['a', 'b'], [1, 2]]), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
      parts: {
        'xl/tables/table1.xml': '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:B2"><tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/></tableColumns></table>',
        'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
      },
    })
    expect(await column([cols, 'settle', 'undo'], 'col', table)).toEqual({ column: 'ab', history: { undo: 0, redo: 1 }, said: [] })
    expect(await column([cols, 'settle', { bobPuts: 'n', r: 1 }, 'settle', 'undo'], 'col', table)).toEqual({ column: 'anb', history: { undo: 0, redo: 0 }, said: [INSERT_KEPT] })
  })
})

describe('collab xlsx: an edit of a selection while the other editor filters its rows (#355)', () => {
  const GRID: (CellSpec | null)[][] = [['kind', 'n', 'm'], ['a', 1, 10], ['b', 2, 20], ['a', 3, 30], ['b', 4, 40], ['a', 5, 50]]
  const RANGE = { r0: 1, c0: 1, r1: 5, c1: 2 }
  const pair = async () => {
    const blob = await book({ sheets: [{ name: 'Data', rows: rows(GRID) }] })
    const hub = new CollabHub()
    const mk = async (name: string) => {
      const client = await DocumentClient.open(blob, { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(50)
      const transport = new MemoryTransport(hub, () => 0)
      return { client, transport, collab: startCollab(client, { transport, room: 'hidden', user: { name } }) }
    }
    const a = await mk('Ann')
    const b = await mk('Bob')
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.sheetOp', 0, { op: 'filter', range: { r0: 0, c0: 0, r1: 5, c1: 2 } })
    await settle([a.collab, b.collab])
    const state = async (x: typeof a) => {
      const zip = await ZipArchive.open(await openSource(await x.client.call('save')))
      return new TextDecoder().decode(await zip.bytes(x.client.info.xlsx!.sheets[0].path)) + new TextDecoder().decode(await zip.bytes('xl/styles.xml').catch(() => new Uint8Array()))
    }
    /** the text of each cell of a column, and its style */
    const column = async (x: typeof a, c: number) => (await x.client.call('xlsx.block', 0, 1, 8)).rows.map((r) => r.cells.find((v) => v[0] === c)?.slice(1, 3).join('/') ?? '')
    const close = () => {
      for (const x of [a, b]) x.collab.close()
      for (const x of [a, b]) x.client.destroy()
    }
    return { a, b, state, column, close }
  }
  type Side = Awaited<ReturnType<typeof pair>>['a']
  const EDITS: Record<string, (x: Side) => Promise<unknown>> = {
    fill: (x) => x.client.call('xlsx.sheetOp', 0, { op: 'fill', range: RANGE, dir: 'down' }),
    series: (x) => x.client.call('xlsx.sheetOp', 0, { op: 'fill', range: RANGE, dir: 'down', mode: 'series', src: { ...RANGE, r1: 1 } }),
    clear: (x) => x.client.call('xlsx.sheetOp', 0, { op: 'clear', range: RANGE }),
    paste: async (x) => x.client.call('xlsx.sheetOp', 0, { op: 'paste', range: RANGE, cells: [[[0, 7, 0]], [[0, 8, 0]], [[0, 9, 0]]], from: { sheet: x.client.info.xlsx!.sheets[0].path, r0: 1, c0: 1 } }),
    format: (x) => x.client.call('xlsx.format', 0, RANGE, { b: true }),
    replace: (x) => x.client.call('xlsx.replace', 0, '0', '9'),
  }
  const filterB = (x: Side) => x.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: 0, shown: ['a'] })
  const showAll = (x: Side) => x.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: 0, shown: null })

  for (const [name, edit] of Object.entries(EDITS)) {
    test(`${name}: every copy writes the rows its author saw, in either order`, async () => {
      // the filter is set (or cleared) by the one, the edit made by the other who has not seen it yet; either first
      for (const [start, change] of [[showAll, filterB], [filterB, showAll]]) {
        for (const editFirst of [false, true]) {
          const { a, b, state, column, close } = await pair()
          await start(a)
          await settle([a.collab, b.collab])
          // what the edit gives where nothing is filtered meanwhile
          const alone = await pair()
          await start(alone.a)
          await edit(alone.a)
          const want = [await alone.column(alone.a, 1), await alone.column(alone.a, 2)]
          alone.close()
          b.transport.drop()
          if (editFirst) {
            await edit(a)
            await settle([a.collab])
            await change(b)
          } else {
            await change(a)
            await settle([a.collab])
            await edit(b)
          }
          b.transport.connect()
          await settle([a.collab, b.collab])
          expect([await column(a, 1), await column(a, 2)]).toEqual(want)
          expect(await state(b)).toBe(await state(a))
          close()
        }
      }
    })
  }

  // each finds nothing to do in the rows its author sees: only the hidden rows (2 and 4, the "b" ones) would take it
  const IDLE: Record<string, [(x: Side) => Promise<unknown>, (x: Side) => Promise<unknown>]> = {
    replace: [async () => {}, (x) => x.client.call('xlsx.replace', 0, '20', 'gone')],
    clear: [(x) => x.client.call('xlsx.sheetOp', 0, { op: 'clear', range: RANGE }), (x) => x.client.call('xlsx.sheetOp', 0, { op: 'clear', range: RANGE })],
    fill: [(x) => x.client.call('xlsx.sheetOp', 0, { op: 'fill', range: RANGE, dir: 'down' }), (x) => x.client.call('xlsx.sheetOp', 0, { op: 'fill', range: RANGE, dir: 'down' })],
    format: [(x) => x.client.call('xlsx.format', 0, RANGE, { b: true }), (x) => x.client.call('xlsx.format', 0, RANGE, { b: true })],
    paste: [async () => {}, (x) => x.client.call('xlsx.sheetOp', 0, { op: 'paste', range: RANGE, cells: [], from: { sheet: x.client.info.xlsx!.sheets[0].path, r0: 1, c0: 1 } })],
  }
  for (const [name, [first, edit]] of Object.entries(IDLE)) {
    test(`${name} with nothing to do in the rows shown does nothing elsewhere either, also where the filter is gone by then`, async () => {
      const { a, b, state, column, close } = await pair()
      await filterB(a)
      await first(a)
      await settle([a.collab, b.collab])
      const before = [await column(a, 1), await column(a, 2)]
      a.transport.drop()
      await edit(a)
      await showAll(b)
      await settle([b.collab])
      a.transport.connect()
      await settle([a.collab, b.collab])
      expect([await column(a, 1), await column(a, 2)]).toEqual(before)
      expect(await state(b)).toBe(await state(a))
      close()
    })
  }

  test('the lines of a pasted text that would reach what is below the list are not shared', async () => {
    const { a, b, state, column, close } = await pair()
    await a.client.call('xlsx.set', 0, [{ r: 6, c: 1, input: 'total' }])
    await filterB(a)
    await settle([a.collab, b.collab])
    const lines = (rows: number[]) => rows.map((r) => ({ r, c: 1, input: '7' }))
    await expect(a.client.call('xlsx.set', 0, lines([1, 3, 5, 6]), { around: true })).rejects.toThrow('cells below the list')
    await a.client.call('xlsx.set', 0, lines([1, 3, 5]), { around: true })
    await settle([a.collab, b.collab])
    expect((await column(b, 1)).slice(0, 6).map((x) => x.split('/')[0])).toEqual(['7', '2', '7', '4', '7', 'total'])
    expect(await state(b)).toBe(await state(a))
    close()
  })

  test('an edit of a selection on a sheet that is gone does nothing', async () => {
    const { a, close } = await pair()
    const sheet = 'xl/worksheets/gone.xml'
    for (const op of [
      { t: 'fmt', id: 'x:1', sheet, range: RANGE, patch: { b: true } },
      { t: 'replace', id: 'x:2', sheet, query: '1', by: '2' },
      { t: 'sheet', id: 'x:3', sheet, op: { op: 'clear', range: RANGE } },
    ] as XOp[])
      expect(await a.client.call('collab.xlsx.apply', op, 'local')).toMatchObject({ res: null, rec: null })
    close()
  })

  test('what a peer sends in place of the rows to leave out is no reason to stop', () => {
    const insert: XOp = { t: 'sheet', id: 'i', sheet: 's', op: { op: 'insertRows', at: 0, n: 1 } }
    const filter: XOp = { t: 'sheet', id: 'f', sheet: 's', op: { op: 'filterBy', col: 0, shown: ['a'] } }
    for (const skip of ['abc', 3, {}, [null], [[5, 1]], [[0, 1e300]]] as any[]) {
      const sent: XOp[] = [
        { t: 'fmt', id: 'a', sheet: 's', range: RANGE, patch: { b: true, skip } },
        { t: 'replace', id: 'b', sheet: 's', query: '1', by: '2', skip },
        { t: 'sheet', id: 'c', sheet: 's', op: { op: 'clear', range: RANGE, skip } },
        { t: 'sheet', id: 'd', sheet: 's', op: { op: 'paste', range: RANGE, cells: [[[0, 1, 0]], [[0, 2, 0]]], from: { sheet: 's', r0: 1, c0: 1 }, skip } },
      ]
      for (const op of sent) {
        expect(transformX(op, insert)).toMatchObject({ id: op.id })
        // (as one that names none: in the hub's order with what changes the rows hidden)
        expect(conflictsX([filter], [op])).toBe(true)
      }
    }
  })

  test('rows inserted above meanwhile: the rows left out move with them', async () => {
    const { a, b, state, column, close } = await pair()
    await filterB(a)
    await settle([a.collab, b.collab])
    b.transport.drop()
    await EDITS.fill(b)
    await a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 2 })
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    expect((await column(a, 1)).slice(-5)).toEqual(['1/0', '2/0', '1/0', '4/0', '1/0'])
    expect(await state(b)).toBe(await state(a))
    close()
  })
})

test('collab xlsx: a sort and a validation set at the same moment leave every copy with the same rules (#358)', async () => {
  // a list on A1 and on D1:D3: the sort moves it from A1 to A2, between the two pieces the other change leaves of D
  const tail = '<dataValidations count="1"><dataValidation type="list" sqref="A1 D1:D3"><formula1>"b"</formula1></dataValidation></dataValidations>'
  const blob = await book({ sheets: [{ name: 'Data', rows: rows([['b'], ['a'], ['c']]), tail }] })
  for (const sortFirst of [false, true]) {
    const hub = new CollabHub()
    const mk = async (name: string) => {
      const client = await DocumentClient.open(blob, { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(50)
      const transport = new MemoryTransport(hub, () => 0)
      return { client, transport, collab: startCollab(client, { transport, room: 'sorted-rules', user: { name } }) }
    }
    const a = await mk('Ann')
    const b = await mk('Bob')
    await settle([a.collab, b.collab])
    const sort = (x: typeof a) => x.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 0, c0: 0, r1: 2, c1: 0 }, col: 0 })
    // (on a cell apart from the sorted ones)
    const validate = (x: typeof a) => x.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 1, c0: 3, r1: 1, c1: 3 }, rule: null })
    b.transport.drop()
    await (sortFirst ? sort : validate)(a)
    await settle([a.collab])
    await (sortFirst ? validate : sort)(b)
    b.transport.connect()
    await settle([a.collab, b.collab])
    const rules = async (x: typeof a) => {
      const zip = await ZipArchive.open(await openSource(await x.client.call('save')))
      return /<dataValidations\b[\s\S]*?<\/dataValidations>/.exec(new TextDecoder().decode(await zip.bytes(x.client.info.xlsx!.sheets[0].path)))?.[0] ?? ''
    }
    expect(await rules(a)).toMatch(/sqref="[^"]*A2/)
    expect(await rules(b)).toBe(await rules(a))
    for (const x of [a, b]) x.collab.close()
    for (const x of [a, b]) x.client.destroy()
  }
})

test('columns widened for what was just written are no undo step of their own in a room, and reach the others (#361)', async () => {
  const hub = new CollabHub()
  const a = await open(hub, 'Ann', () => 0)
  const b = await open(hub, 'Bo', () => 0)
  const both = [a.collab, b.collab]
  await settle(both)
  const typed = await a.client.call('xlsx.set', 0, [{ r: 11, c: 9, input: '$1,000.50' }])
  const widen = (px: number) => a.client.call('xlsx.sheetOp', 0, { op: 'widen', cols: [{ c: 9, px }, { c: 10, px }, { c: 12, px: px + 20 }], joins: typed!.step })
  // (an edit made in between is a step of its own, undone and redone without them)
  await a.client.call('xlsx.set', 0, [{ r: 11, c: 9, input: '$2,000.50' }])
  await a.client.call('xlsx.undo')
  const wide = await widen(150)
  await settle(both)
  expect(getLocalHistory(a.client)).toEqual({ undo: 1, redo: 1 })
  const colInfo = wide!.layout!.colInfo!
  expect([9, 10, 11, 12].map((c) => colInfo.find((i) => i.min <= c && c <= i.max)?.w)).toEqual([150, 150, undefined, 170])
  expect(await a.client.direct('collab.digest')).toBe(await b.client.direct('collab.digest'))
  await a.client.call('xlsx.undo')
  await settle(both)
  for (const c of [a, b]) expect((await c.client.call('xlsx.cell', 0, 11, 9))?.value ?? '').toBe('')
  expect(getLocalHistory(a.client)).toEqual({ undo: 0, redo: 2 })
  // (sent once it was undone: nothing to widen for, and it can still be redone)
  expect(await widen(300)).toBeNull()
  expect(getLocalHistory(a.client)).toEqual({ undo: 0, redo: 2 })
  expect(await a.client.direct('collab.digest')).toBe(await b.client.direct('collab.digest'))
  for (const c of [a, b]) (c.collab.close(), c.client.destroy())
})

describe('collab xlsx: a sort where a formula fills cells', () => {
  const join = async (hub: CollabHub, name: string, src: Blob, latency = () => 1, base = 0) => {
    const client = await DocumentClient.open(src, { worker: false })
    await client.call('xlsx.load', 0)
    await client.call('xlsx.load', 1)
    const collab = startCollab(client, { transport: new MemoryTransport(hub, latency), room: 'x', user: { name }, base })
    for (let i = 0; i < 300 && collab.status !== 'live'; i++) await sleep(5)
    return { client, collab }
  }
  type Copy = Awaited<ReturnType<typeof join>>
  const see = async (c: Copy) => {
    const out: string[] = []
    for (let r = 0; r < 4; r++) {
      const row: unknown[] = []
      for (let k = 0; k < 6; k++) {
        const x = await c.client.call('xlsx.cell', 0, r, k)
        row.push(x?.formula ? `${x.formula}:${x.value}` : (x?.value ?? ''))
      }
      out.push(row.join(';'))
    }
    return out
  }
  const saved = async (c: Copy) => {
    const zip = await ZipArchive.open(await openSource(await c.client.call('save')))
    return Promise.all(['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml'].map(async (p) => new TextDecoder().decode(await zip.bytes(p))))
  }
  const same = async (copies: Copy[]) => {
    await settle(copies.map((c) => c.collab))
    await sleep(30)
    const [first, ...rest] = await Promise.all(copies.map(async (c) => [await c.client.direct('collab.digest'), await see(c), await saved(c)] as const))
    for (const other of rest) expect(other).toEqual(first)
  }
  const source = () => book({ sheets: [{ name: 'S', rows: rows([['k', 3, 10], ['a', 1, 20], ['b', 2, 30]]) }, { name: 'T', rows: rows([[1, 1]]) }] })

  test('the copy that takes it made it, whatever the formula fills there by then', async () => {
    const all: Range = { r0: 0, c0: 0, r1: 2, c1: 3 }
    for (const [formula, range, col] of [
      // in the range, one value where the sort is made and two where it arrives
      ['=OFFSET($A$1,0,0,1,T!$A$1)', all, 1],
      // outside the range, growing into it (#556)
      ['=OFFSET($A$1,0,0,2*T!$A$1-1,1)', { r0: 1, c0: 3, r1: 2, c1: 4 }, 4],
    ] as const) {
      const hub = new CollabHub()
      const src = await source()
      const [a, b] = [await join(hub, 'A', src), await join(hub, 'B', src)]
      await a.client.call('xlsx.set', 0, [{ r: 0, c: 3, input: formula }])
      await a.client.call('xlsx.set', 0, [{ r: 1, c: 4, input: '2' }, { r: 2, c: 4, input: '1' }])
      await settle([a.collab, b.collab])
      // the server takes B's edit first
      const typed = b.client.call('xlsx.set', 1, [{ r: 0, c: 0, input: '2' }])
      const sorted = a.client.call('xlsx.sheetOp', 0, { op: 'sort', range, col })
      await Promise.all([typed, sorted])
      await same([a, b])
      const c = await join(hub, 'C', src)
      await same([a, b, c])
      // and takes it back, over the cells the formula fills now
      await a.client.call('xlsx.undo')
      await same([a, b, c])
      await a.client.call('xlsx.redo')
      await same([a, b, c])
      for (const x of [a, b, c]) x.collab.close()
    }
  }, 60_000)

  test('of two formulas that would fill one cell the same one does in every copy, also one that joined from a snapshot', async () => {
    const clear = async (c: Copy) => void (await c.client.call('xlsx.set', 0, [{ r: 3, c: 1, input: '' }]))
    const wait = async (cs: Copy[]) => settle(cs.map((c) => c.collab))
    const undo = (c: Copy) => c.client.call('xlsx.undo')
    const sort = (c: Copy) => c.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 2, c0: 1, r1: 4, c1: 2 }, col: 2 })
    for (const [before, after, size] of [
      [sort, undo],
      [async (c: Copy) => [await sort(c), await undo(c)], (c: Copy) => c.client.call('xlsx.redo')],
      // (a cell in the way of both, cleared)
      [(c: Copy) => c.client.call('xlsx.set', 0, [{ r: 3, c: 1, input: 'x' }]), clear],
      // (both grow at once, over what they read)
      [async () => {}, (c: Copy) => c.client.call('xlsx.set', 1, [{ r: 0, c: 0, input: '2' }]), 'T!$A$1'],
    ] as [(c: Copy) => Promise<unknown>, (c: Copy) => Promise<unknown>, string?][])
      for (const lowerFirst of [true, false]) {
        const hub = new CollabHub()
        const src = await book({ sheets: [{ name: 'S', rows: rows([[null], [null], [null, null, 3], [null, null, 1], [null, null, 2]]) }, { name: 'T', rows: rows([[1]]) }] })
        const [a, b] = [await join(hub, 'A', src), await join(hub, 'B', src)]
        await before(a)
        await wait([a, b])
        // (they cross in B4)
        const typed = [{ r: 3, c: 0, input: `=SEQUENCE(1,${size ?? 2})` }, { r: 1, c: 1, input: `=SEQUENCE(${size ? `1+${size}` : 3})` }]
        for (const cell of lowerFirst ? typed : typed.reverse()) await b.client.call('xlsx.set', 0, [cell])
        await wait([a, b])
        const server = await DocumentClient.open(src, { worker: false })
        const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('x')!.log })))
        const held = await server.call('save')
        expect(hub.snapshot('x', snap)).toBe(true)
        const c = await join(hub, 'C', held, () => 1, snap.seq)
        await after(a)
        await same([a, b, c])
        // one of them fills the cell
        expect([(await a.client.call('xlsx.cell', 0, 1, 1))?.value, (await a.client.call('xlsx.cell', 0, 3, 0))?.value].filter((v) => v === '#SPILL!')).toHaveLength(1)
        for (const x of [a, b, c]) x.collab.close()
        server.destroy()
      }
  }, 60_000)

  test('random sorts against edits of what formulas read: they grow, shrink and are blocked, and the copies stay alike', async () => {
    let sorts = 0
    let filled = 0
    for (let seed = 1; seed <= 12; seed++) {
      const random = lcg(seed)
      const pick = (n: number) => Math.floor(random() * n)
      const hub = new CollabHub()
      const src = await source()
      const [a, b] = [await join(hub, 'A', src, () => 1 + pick(4)), await join(hub, 'B', src, () => 1 + pick(4))]
      // one formula beside the columns sorted or among them, one below them
      await a.client.call('xlsx.set', 0, [{ r: 0, c: 2 + pick(3), input: '=SEQUENCE(T!$A$1,T!$B$1)' }])
      await a.client.call('xlsx.set', 0, [{ r: 4, c: 0, input: '=OFFSET($A$1,0,0,1,T!$B$1)' }])
      await settle([a.collab, b.collab])
      for (let step = 0; step < 8; step++) {
        const c0 = pick(3)
        const range = { r0: pick(2), c0, r1: 2 + pick(2), c1: c0 + 1 + pick(3) }
        const edit = random() < 0.7
          ? b.client.call('xlsx.set', 1, [{ r: 0, c: pick(2), input: String(1 + pick(3)) }])
          : b.client.call('xlsx.set', 0, [{ r: pick(4), c: pick(6), input: random() < 0.5 ? '' : String(pick(9)) }])
        const act = random() < 0.2
          ? a.client.call('xlsx.undo')
          : a.client.call('xlsx.sheetOp', 0, { op: 'sort', range, col: range.c0 + pick(2), desc: random() < 0.5 }).then(() => sorts++)
        // (refused where it is made, when a formula fills cells of the range there)
        await Promise.all([edit, act.catch((e: Error) => (/dynamic array/.test(e.message) ? filled++ : Promise.reject(e)))])
        await same([a, b])
      }
      const c = await join(hub, 'C', src)
      await same([a, b, c])
      for (const x of [a, b, c]) x.collab.close()
    }
    expect(sorts).toBeGreaterThan(20)
    expect(filled).toBeGreaterThan(5)
  }, 180_000)
})

describe('collab xlsx: an edit larger than the room takes', () => {
  /** two copies in a room; Ann's hears of a hub that takes `parts` characters */
  const pair = async (parts: number) => {
    const hub = new CollabHub()
    const join = async (name: string) => {
      const client = await DocumentClient.open(await book({ sheets: [{ name: 'Data', rows: rows([['first']]) + '<row r="401"><c r="A401"><f t="array" ref="A401:A402">{1;2}</f><v>1</v></c></row><row r="402"><c r="A402"><v>2</v></c></row>' }] }), { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(20)
      const transport = new MemoryTransport(hub)
      const collab = startCollab(client, { transport, room: 'x', user: { name } })
      const on = transport.onMessage!
      if (name === 'Ann') transport.onMessage = (m) => on(m.t === 'welcome' ? { ...m, parts } : m)
      return { client, collab, transport }
    }
    const a = await join('Ann')
    const b = await join('Bob')
    await settle([a.collab, b.collab])
    return { a, b, hub }
  }
  type Copy = Awaited<ReturnType<typeof pair>>['a']
  const said = (p: Promise<unknown>) => p.then(() => 'made', (e: Error) => e.message)
  const at = async (x: Copy, r: number, c: number) => (await x.client.call('xlsx.block', 0, r, r + 1)).rows.find((y) => y.r === r)?.cells.find((y) => y[0] === c)?.[1] || undefined
  const same = async (a: Copy, b: Copy) => {
    await settle([a.collab, b.collab])
    expect(await b.client.direct('collab.digest')).toBe(await a.client.direct('collab.digest'))
  }
  const fill = async (x: Copy, from: number, n: number) => x.client.call('xlsx.set', 0, Array.from({ length: n }, (_, i) => ({ r: from + i, c: 0, input: `row ${from + i} ${'x'.repeat(200)}` })))
  const column: Range = { r0: 0, c0: 0, r1: 399, c1: 0 }
  /** `ask`, too large only as it is about to be sent: with what applying it wrote on it */
  const grownOver = async (x: Copy, ask: () => Promise<unknown>) => {
    const { fits } = x.collab.session
    let n = 0
    x.collab.session.fits = () => !n++
    const res = await said(ask())
    x.collab.session.fits = fits
    expect(n).toBe(2)
    return res
  }

  test('an undo of it is refused and passed by: the copies stay equal, and undo, redo and later edits go on', async () => {
    const { a, b } = await pair(60_000)
    await a.client.call('xlsx.set', 0, [{ r: 0, c: 3, input: 'before' }])
    for (let i = 0; i < 4; i++) await fill(a, i * 100, 100)
    await a.client.call('xlsx.sheetOp', 0, { op: 'clear', range: column })
    await a.client.call('xlsx.set', 0, [{ r: 0, c: 4, input: 'after' }])
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    expect(await said(a.client.call('xlsx.undo'))).toBe(TOO_LARGE)
    expect([a.collab.status, a.collab.pending, await at(a, 0, 0)]).toEqual(['live', 0, undefined])
    await same(a, b)
    // (the step before it is what the next undo takes: the last rows filled, which the clear emptied since)
    expect(getLocalHistory(a.client)).toEqual({ undo: 5, redo: 1 })
    await a.client.call('xlsx.redo')
    await a.client.call('xlsx.set', 0, [{ r: 5, c: 5, input: 'later' }])
    await same(a, b)
    expect([await at(b, 0, 4), await at(b, 5, 5)]).toEqual(['after', 'later'])
    // typed at once, it is refused before anything of it is there
    expect(await said(fill(a, 0, 400))).toBe(TOO_LARGE)
    expect(await at(a, 1, 0)).toBeUndefined()
    expect(getLocalHistory(a.client)).toEqual({ undo: 7, redo: 0 })
    // and so while the connection is down, from what the hub said before
    a.transport.drop()
    expect(await said(fill(a, 0, 400))).toBe(TOO_LARGE)
    await fill(a, 0, 50)
    a.transport.connect()
    await same(a, b)
    expect(await at(b, 49, 0)).toStartWith('row 49')
    for (const x of [a, b]) x.collab.close()
  })

  test('cells cut and pasted are never left half done', async () => {
    const { a, b, hub } = await pair(60_000)
    for (let i = 0; i < 4; i++) await fill(a, i * 100, 100)
    const paste = async (r1: number, c: number) => {
      const clip = await a.client.call('xlsx.copy', 0, { ...column, r1 })
      return a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: { r0: 0, c0: c, r1, c1: c }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true, clears: true })
    }
    // too large: nothing is cleared
    await settle([a.collab, b.collab])
    const { rev } = a.collab.session
    expect(await said(paste(399, 2))).toBe(TOO_LARGE)
    await same(a, b)
    expect([a.collab.session.rev, (await at(b, 399, 0))?.slice(0, 7), await at(b, 399, 2)]).toEqual([rev, 'row 399', undefined])
    // refused for what is where they go, over the cells cut themselves: known once they are cleared, before anybody hears
    const { rev: held } = a.collab.session
    const clip = await a.client.call('xlsx.copy', 0, { r0: 300, c0: 0, r1: 399, c1: 0 })
    expect(await said(a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: { r0: 301, c0: 0, r1: 400, c1: 0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 300, c0: 0 }, moved: true, clears: true }))).toBe(ARRAY_PART)
    await same(a, b)
    expect([a.collab.session.rev, (await at(a, 300, 0))?.slice(0, 7), (await at(a, 399, 0))?.slice(0, 7)]).toEqual([held, 'row 300', 'row 399'])
    // its undo, or its redo, is refused once both halves say what they change
    for (const which of ['undo', 'redo'] as const) {
      await paste(49, 2)
      await a.collab.session.idle()
      // (one batch: the room has both or neither, whatever becomes of this copy)
      expect(hub.rooms.get('x')!.log.at(-1)!.ops.map((o) => ((o as XOp & { op: SheetOp }).op as SheetOp).op)).toEqual(['clear', 'paste'])
      if (which === 'redo') await a.client.call('xlsx.undo')
      await a.collab.session.idle()
      const held = [await at(a, 9, 0), await at(a, 9, 2)]
      expect(held.filter((x) => x).length).toBe(1)
      expect(await grownOver(a, () => a.client.call(`xlsx.${which}`))).toBe(TOO_LARGE)
      await same(a, b)
      expect([await at(a, 9, 0), await at(a, 9, 2), a.collab.status]).toEqual([...held, 'live'])
      // (back to column A for the next round)
      await fill(a, 0, 50)
      await a.client.call('xlsx.sheetOp', 0, { op: 'clear', range: { r0: 0, c0: 2, r1: 49, c1: 2 } })
    }
    for (const x of [a, b]) x.collab.close()
  })

  test('nor are an edit and the heights of its rows, and heights that are refused leave the edit a step of its own', async () => {
    const { a, b } = await pair(60_000)
    await fill(a, 0, 20)
    await a.client.call('xlsx.set', 0, [{ r: 0, c: 3, input: 'before' }])
    const wrap = async (rows: [number, number, number][]) => {
      const res = (await a.client.call('xlsx.format', 0, { r0: 0, c0: 0, r1: 19, c1: 0 }, { wrap: true }))!
      return said(a.client.call('xlsx.sheetOp', 0, { op: 'rowHeights', rows, joins: res.step }))
    }
    const looks = async () => (await same(a, b), a.client.direct('collab.digest'))
    const plain = await looks()
    expect(await wrap(Array.from({ length: 9000 }, (_, i): [number, number, number] => [i, i, 40 + (i % 9)]))).toBe(TOO_LARGE)
    expect(getLocalHistory(a.client)).toEqual({ undo: 3, redo: 0 })
    await a.client.call('xlsx.undo')
    expect(await looks()).toBe(plain)
    for (const which of ['undo', 'redo'] as const) {
      expect(await wrap([[0, 19, 60]])).toBe('made')
      if (which === 'redo') await a.client.call('xlsx.undo')
      const held = await looks()
      const { undo } = getLocalHistory(a.client)!
      expect(await grownOver(a, () => a.client.call(`xlsx.${which}`))).toBe(TOO_LARGE)
      expect(await looks()).toBe(held)
      // (both are passed by, as one step)
      expect(getLocalHistory(a.client)).toEqual({ undo: which === 'undo' ? undo - 1 : undo, redo: 0 })
      await a.client.call('xlsx.format', 0, { r0: 0, c0: 0, r1: 19, c1: 0 }, { wrap: false })
      await a.client.call('xlsx.sheetOp', 0, { op: 'rowHeight', r0: 0, r1: 19, px: 30 })
    }
    for (const x of [a, b]) x.collab.close()
  })

  test('with a hub that takes no parts, cells whose halves are too large for one message go in two', async () => {
    const { a, b, hub } = await pair(0)
    const sizes: number[] = []
    const send = a.transport.send.bind(a.transport)
    a.transport.send = (m) => (m.t === 'ops' && sizes.push(encode(m).length), send(m))
    const [n, text] = [200, 'long text '.repeat(3000)]
    for (let i = 0; i < 4; i++) await a.client.call('xlsx.set', 0, Array.from({ length: n / 4 }, (_, j) => ({ r: (i * n) / 4 + j, c: 0, input: `${j} ${text}` })))
    await same(a, b)
    const range = { r0: 0, c0: 0, r1: n - 1, c1: 0 }
    const clip = await a.client.call('xlsx.copy', 0, range)
    const has = async (x: Copy) => [!!(await at(x, 150, 0)), !!(await at(x, 150, 2))]
    const seen: unknown[] = []
    for (const step of [() => a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: { ...range, c0: 2, c1: 2 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true, clears: true }), () => a.client.call('xlsx.undo'), () => a.client.call('xlsx.redo')]) {
      sizes.length = 0
      const { seq } = hub.rooms.get('x')!
      expect(await said(step())).toBe('made')
      await same(a, b)
      seen.push([await has(b), hub.rooms.get('x')!.seq - seq, Math.max(...sizes) < 8 * 1024 * 1024])
    }
    // (the clear and the paste fit in one; the undo and the redo say the text in each half)
    expect(seen).toEqual([[[false, true], 1, true], [[true, false], 2, true], [[false, true], 2, true]])
    for (const x of [a, b]) x.collab.close()
  }, 60_000)

  const cut = async (a: Copy, n: number) => {
    const range = { r0: 0, c0: 0, r1: n - 1, c1: 0 }
    const clip = await a.client.call('xlsx.copy', 0, range)
    return a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: { ...range, c0: 2, c1: 2 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true, clears: true })
  }

  test('cells cut take two ids and one for their batch, however their undo is measured: a room takes back what is among the last of them', async () => {
    const { a, b } = await pair(60_000)
    await fill(a, 0, 3)
    const at = () => Number(a.collab.session.nextId().split('.')[1])
    await same(a, b)
    const before = at()
    await cut(a, 3)
    await same(a, b)
    expect(at() - before - 1).toBe(3)
    for (const x of [a, b]) x.collab.close()
  })

  test('the oldest of two hundred steps goes with its other half', async () => {
    const { a, b } = await pair(60_000)
    await fill(a, 0, 3)
    await cut(a, 3)
    for (let i = 0; i < 198; i++) await a.client.call('xlsx.set', 0, [{ r: i, c: 7, input: `${i}` }])
    // (the cut is two of the two hundred)
    const full = getLocalHistory(a.client)!.undo
    await a.client.call('xlsx.set', 0, [{ r: 198, c: 7, input: '198' }])
    expect([full, getLocalHistory(a.client)!.undo]).toEqual([199, 199])
    for (const x of [a, b]) x.collab.close()
  }, 60_000)

  test('a document closed while a cut is measured: whoever asked is answered', async () => {
    const { a, b } = await pair(60_000)
    await fill(a, 0, 3)
    const direct = a.client.direct.bind(a.client) as (...args: unknown[]) => Promise<unknown>
    a.client.direct = ((method: string, ...args: unknown[]) => {
      if (method === 'collab.xlsx.records') a.collab.close(), a.client.destroy()
      return direct(method, ...args)
    }) as typeof a.client.direct
    expect(await Promise.race([said(cut(a, 3)), new Promise((r) => setTimeout(() => r('no answer'), 2000))])).toBe('Document closed')
    b.collab.close()
  })

  test('an edit that is refused leaves all of the two hundred steps before it', async () => {
    const { a, b } = await pair(60_000)
    for (let i = 0; i < 202; i++) await a.client.call('xlsx.set', 0, [{ r: i, c: 7, input: `${i}` }])
    expect(getLocalHistory(a.client)).toEqual({ undo: 200, redo: 0 })
    expect(await said(fill(a, 0, 400))).toBe(TOO_LARGE)
    expect(getLocalHistory(a.client)).toEqual({ undo: 200, redo: 0 })
    await a.client.call('xlsx.undo')
    await same(a, b)
    expect([await at(b, 200, 7), await at(b, 201, 7)]).toEqual(['200', undefined])
    for (const x of [a, b]) x.collab.close()
  }, 60_000)

  test('the formats of a block, larger with what they say than as asked, are refused and taken back', async () => {
    const { a, b } = await pair(6000)
    for (let r = 0; r < 60; r++) await a.client.call('xlsx.format', 0, { r0: r, c0: 0, r1: r, c1: 0 }, { color: `#0000${(r + 16).toString(16)}` })
    const block = await a.client.call('xlsx.formats', 0, { r0: 0, c0: 0, r1: 59, c1: 0 })
    const sizes: boolean[] = []
    const { fits } = a.collab.session
    a.collab.session.fits = (ops) => {
      const ok = fits.call(a.collab.session, ops)
      if ((ops[0] as XOp).t === 'fmt') sizes.push(ok)
      return ok
    }
    await same(a, b)
    const held = await a.client.direct('collab.digest')
    const { undo } = getLocalHistory(a.client)!
    expect(await said(a.client.call('xlsx.format', 0, { r0: 0, c0: 5, r1: 59, c1: 5 }, { block }))).toBe(TOO_LARGE)
    expect(sizes).toEqual([true, false])
    await same(a, b)
    expect(await a.client.direct('collab.digest')).toBe(held)
    expect(getLocalHistory(a.client)!.undo).toBe(undo)
    for (const x of [a, b]) x.collab.close()
  })
})

describe('collab xlsx: paint format of a block and rows measured by a file', () => {
  test('every copy ends alike, also with a paint of another at the same moment, and Undo takes mine back', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bo', () => 0)
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.format', 0, { r0: 0, c0: 0, r1: 0, c1: 0 }, { b: true })
    await a.client.call('xlsx.format', 0, { r0: 1, c0: 0, r1: 1, c1: 0 }, { i: true, fill: '#ff0000' })
    await settle([a.collab, b.collab])
    const block = await a.client.call('xlsx.formats', 0, { r0: 0, c0: 0, r1: 1, c1: 0 })
    const styles = async (c: DocumentClient) => (await c.call('xlsx.block', 0, 4, 8)).rows.map((r) => r.cells.find((x) => x[0] === 5)?.[2] ?? 0)
    const was = await styles(b.client)
    await Promise.all([
      a.client.call('xlsx.format', 0, { r0: 4, c0: 5, r1: 7, c1: 5 }, { block }),
      b.client.call('xlsx.format', 0, { r0: 0, c0: 6, r1: 0, c1: 6 }, { u: true }),
    ])
    await settle([a.collab, b.collab])
    expect(await dump(b.client)).toBe(await dump(a.client))
    const painted = await styles(b.client)
    expect(painted[0]).toBe(painted[2])
    expect(painted[1]).toBe(painted[3])
    expect(painted[0]).not.toBe(painted[1])
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    expect(await styles(b.client)).toEqual(was)
    expect(await dump(b.client)).toBe(await dump(a.client))
    a.collab.close()
    b.collab.close()
  })
})

describe('collab xlsx: Wrap text on merged cells', () => {
  const R = 60
  const C = 30
  const range = { r0: R, c0: C, r1: R + 1, c1: C + 1 }
  /** the room, with two merged cells of long texts in rows R and R + 1 */
  async function merged() {
    const hub = new CollabHub()
    const mk = async (name: string) => {
      const client = await DocumentClient.open(file('sample.xlsx'), { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(50)
      const transport = new MemoryTransport(hub, () => 0)
      return { client, transport, collab: startCollab(client, { transport, room: 'wrapped', user: { name } }) }
    }
    const a = await mk('Ann')
    const b = await mk('Bo')
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.set', 0, [{ r: R, c: C, input: 'a long text of many words' }, { r: R + 1, c: C, input: 'another long text of words' }])
    for (const r of [R, R + 1]) await a.client.call('xlsx.sheetOp', 0, { op: 'merge', range: { r0: r, c0: C, r1: r, c1: C + 1 } })
    await settle([a.collab, b.collab])
    return { a, b }
  }
  type Copy = Awaited<ReturnType<typeof merged>>['a']
  /** what the view sends when Wrap text is pressed on them, the heights as it measured them */
  const wrap = async (x: Copy) => {
    const res = (await x.client.call('xlsx.format', 0, range, { wrap: true }))!
    await x.client.call('xlsx.sheetOp', 0, { op: 'rowHeights', rows: [[R, R + 1, 80]], joins: res.step })
  }
  const wraps = async (x: Copy) => {
    const si = (await x.client.call('xlsx.block', 0, R, R + 1)).rows[0].cells.find((c) => c[0] === C)![2]
    return x.client.info.xlsx!.styles[si].whiteSpace === 'pre-wrap'
  }
  /** what each copy saves of its rows, and the two alike */
  const alike = async (a: Copy, b: Copy) => {
    const xml = async (x: Copy) => (await ZipArchive.open(await openSource(await x.client.call('save')))).bytes('xl/worksheets/sheet1.xml').then((u) => new TextDecoder().decode(u))
    const [one, two] = [await xml(a), await xml(b)]
    expect(two).toBe(one)
    return [...one.matchAll(/<row r="(\d+)"([^>]*)>/g)].filter((m) => Number(m[1]) > R && Number(m[1]) <= R + 3).map((m) => `${m[1]}:${/ ht="([^"]*)"/.exec(m[2])?.[1] ?? ''}`)
  }
  const close = (a: Copy, b: Copy) => {
    a.collab.close()
    b.collab.close()
    a.client.destroy()
    b.client.destroy()
  }

  test('one Undo takes back the wrap and the heights, and one Redo makes both again', async () => {
    const { a, b } = await merged()
    const before = await alike(a, b)
    const was = getLocalHistory(a.client)!.undo
    await wrap(a)
    await settle([a.collab, b.collab])
    expect(await alike(a, b)).toEqual([`${R + 1}:60`, `${R + 2}:60`])
    expect(getLocalHistory(a.client)!.undo).toBe(was + 1)
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    expect(await alike(a, b)).toEqual(before)
    expect(await wraps(a)).toBe(false)
    await a.client.call('xlsx.redo')
    await settle([a.collab, b.collab])
    expect(await alike(a, b)).toEqual([`${R + 1}:60`, `${R + 2}:60`])
    close(a, b)
  })

  for (const first of ['the wrap', 'the height set by hand'] as const)
    test(`another sets a row’s height by hand meanwhile, ${first} first: both copies end alike`, async () => {
      const { a, b } = await merged()
      const late = first === 'the wrap' ? b : a
      const byHand = () => b.client.call('xlsx.sheetOp', 0, { op: 'rowHeight', r0: R, r1: R, px: 40 })
      late.transport.drop()
      if (first === 'the wrap') {
        await byHand()
        await wrap(a)
        await settle([a.collab])
      } else {
        await wrap(a)
        await byHand()
        await settle([b.collab])
      }
      late.transport.connect()
      await settle([a.collab, b.collab])
      // (the one sequenced later wins the row both gave a height)
      expect(await alike(a, b)).toEqual([`${R + 1}:${first === 'the wrap' ? 30 : 60}`, `${R + 2}:60`])
      await a.client.call('xlsx.undo')
      await settle([a.collab, b.collab])
      await alike(a, b)
      expect(await wraps(a)).toBe(false)
      close(a, b)
    })

  test('rows put in above and a text typed in the row, offline, while another wraps: the heights go with their rows', async () => {
    const { a, b } = await merged()
    b.transport.drop()
    await b.client.call('xlsx.set', 0, [{ r: R, c: C, input: 'typed meanwhile' }])
    // (rows wait for the others: the call ends once the room is reached again)
    const inserted = b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: R, n: 1 })
    await wrap(a)
    await settle([a.collab])
    b.transport.connect()
    await inserted
    await settle([a.collab, b.collab])
    expect((await a.client.call('xlsx.cell', 0, R + 1, C))!.value).toBe('typed meanwhile')
    expect((await alike(a, b)).filter((x) => x.endsWith(':60'))).toEqual([`${R + 2}:60`, `${R + 3}:60`])
    close(a, b)
  })
})

/**
 * What one action shares is there for everybody or for nobody, whatever the room takes: each action is made under every
 * limit around the sizes it goes through (as asked, and as sent, with what applying it wrote on it).
 */
import { describe, expect, test } from 'bun:test'
import { DocumentClient } from '../src/core/worker/client'
import { startCollab, type Collab } from '../src/collab'
import { encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import { getLocalHistory } from '../src/collab/hosts'
import { TOO_LARGE } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { SheetOp } from '../src/core/xlsx/types'
import { book, rows } from './xlsx-builder'

type Copy = { client: DocumentClient; collab: Collab }
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const said = (p: Promise<unknown>) => p.then(() => 'made', (e: Error) => e.message)

async function join(hub: CollabHub, file: Blob, name: string): Promise<Copy> {
  const client = await DocumentClient.open(file, { worker: false })
  if (client.kind === 'xlsx') for (const i of client.info.xlsx!.sheets.keys()) await client.call('xlsx.load', i)
  return { client, collab: startCollab(client, { transport: new MemoryTransport(hub), room: 'r', user: { name }, keepUnsent: false }) }
}

async function settle(cs: Copy[]) {
  for (let i = 0; i < 2000; i++) {
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.status === 'live' && !c.collab.pending) && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
    await sleep(1)
  }
  throw new Error('did not settle: ' + cs.map((c) => `${c.collab.status} ${c.collab.session.error}`).join())
}

/** what the document holds, the same in both copies */
async function held(cs: Copy[]) {
  await settle(cs)
  const [one, two] = await Promise.all(cs.map((c) => c.client.direct('collab.digest')))
  expect(two).toBe(one)
  return one
}

/**
 * Makes `act`, takes it back, makes it again, under limits around every size a batch of it is measured at. `ready`
 * brings the document to where it starts, without a limit. `takes`: how many steps of undo it is (a table that takes in
 * what is beside it is one of its own). `moves`: made, it can be taken back.
 */
async function sweep(file: () => Promise<Blob>, ready: (c: Copy) => Promise<unknown>, act: (c: Copy) => Promise<unknown>, undo: 'xlsx' | 'pptx', takes = 1, moves = false) {
  const back = (c: Copy) => (undo === 'xlsx' ? c.client.call('xlsx.undo') : c.client.call('pptx.undo'))
  const again = (c: Copy) => (undo === 'xlsx' ? c.client.call('xlsx.redo') : c.client.call('pptx.undo', true))
  const steps = [act, ...Array.from({ length: takes }, () => back), ...Array.from({ length: takes }, () => again)]
  const count = async (c: Copy) => (undo === 'xlsx' ? getLocalHistory(c.client)! : await c.client.call('pptx.history'))
  const run = async (limit: number | undefined) => {
    const hub = new CollabHub()
    const bytes = await file()
    const [a, b] = [await join(hub, bytes, 'Ann'), await join(hub, bytes, 'Bob')]
    await settle([a, b])
    await ready(a)
    const states = [await held([a, b])]
    const session = a.collab.session as unknown as { most: number; fits(ops: unknown[]): boolean }
    if (limit !== undefined) session.most = limit
    const sizes = new Set<number>()
    const { fits } = session
    session.fits = (ops) => (sizes.add(encode(ops).length), fits.call(session, ops))
    const results: string[] = []
    for (const [i, step] of steps.entries()) {
      const was = await count(a)
      const { rev } = a.collab.session
      const res = await said(step(a))
      results.push(res)
      states.push(await held([a, b]))
      if (res === 'made') continue
      expect(res).toBe(TOO_LARGE)
      // nothing of it is anywhere, and nobody heard of it
      expect([states[i + 1], a.collab.session.rev]).toEqual([states[i], rev])
      const now = await count(a)
      // (an undo or a redo that is too large stays so: passed by. An edit leaves the steps as they were)
      expect(now).toEqual(i === 0 ? was : i <= takes ? { undo: was.undo - 1, redo: was.redo } : { undo: was.undo, redo: was.redo - 1 })
      break
    }
    // the document goes on
    session.most = 0
    if (undo === 'xlsx') await a.client.call('xlsx.set', 0, [{ r: 99, c: 30, input: 'later' }])
    else await a.client.call('pptx.slides', { op: 'hide', index: 1, hidden: true })
    await held([a, b])
    for (const c of [a, b]) {
      c.collab.close()
      c.client.destroy()
    }
    return { sizes: [...sizes], states, results }
  }
  const whole = await run(undefined)
  expect(whole.results).toEqual(steps.map(() => 'made'))
  expect(whole.states[1]).not.toBe(whole.states[0])
  expect([whole.states[takes + 1], whole.states.at(-1)]).toEqual([whole.states[0], whole.states[1]])
  const around = whole.sizes.flatMap((n) => [n - 1, n, n + 1])
  const [low, high] = [Math.min(...whole.sizes), Math.max(...whole.sizes)]
  const between = Array.from({ length: 12 }, (_, i) => Math.round(low / 2 + ((high * 1.1 - low / 2) * i) / 11))
  const seen = new Set<string>()
  for (const limit of new Set([...around, ...between])) {
    const { results, states } = await run(limit)
    // (new shapes have ids by chance: what they came to is another state each time)
    const all = undo === 'xlsx' ? whole.states : [states[0], states[1], states[0], states[1]]
    results.forEach((res, i) => expect([limit, i, states[i + 1]]).toEqual([limit, i, res === 'made' ? all[i + 1] : states[i]]))
    if (moves) expect([limit, results.slice(1)]).toEqual([limit, results[0] === 'made' ? ['made', 'made'] : []])
    seen.add(results.join())
  }
  // (from nothing made to all of it)
  expect(seen.size).toBeGreaterThan(1)
}

/** a workbook with a table `T` (Name, Sum) in A1:B3, and another sheet */
const table = () =>
  book({
    sheets: [
      { name: 'Data', rows: rows([['Name', 'Sum'], ['x', 1], ['y', 2]]), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' },
      { name: 'Other', rows: rows([['o']]) },
    ],
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>`,
      'xl/tables/table1.xml': '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:B3"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Name"/><tableColumn id="2" name="Sum"/></tableColumns></table>',
    },
  })

describe('an edit of a workbook is there whole or not at all', () => {
  const N = 24
  const col = (c: number, r0 = 10) => ({ r0, c0: c, r1: r0 + N - 1, c1: c })
  /** a column of texts that JSON escapes, each with a format of its own */
  const ready = async ({ client }: Copy) => {
    await client.call('xlsx.set', 0, Array.from({ length: N }, (_, i) => ({ r: 10 + i, c: 4, input: `v${(i * 7) % N} "${'q'.repeat(60)}\\"` })))
    for (let i = 0; i < N; i++) await client.call('xlsx.format', 0, { r0: 10 + i, c0: 4, r1: 10 + i, c1: 4 }, { b: true, fill: `#1000${(16 + i * 7).toString(16)}`, sz: 8 + i })
  }
  const paste = async ({ client }: Copy, at: number, to: { sheet?: number; r?: number; c: number }, cut: boolean) => {
    const clip = await client.call('xlsx.copy', at, col(4))
    const r0 = to.r ?? 10
    return client.call('xlsx.sheetOp', to.sheet ?? at, { op: 'paste', range: col(to.c, r0), cells: clip.cells, from: { sheet: clip.sheet, r0: 10, c0: 4 }, ...(cut ? { moved: true, clears: true } : {}), grow: true })
  }
  const op = (o: SheetOp) => (c: Copy) => c.client.call('xlsx.sheetOp', 0, o)

  const acts: Record<string, (c: Copy) => Promise<unknown>> = {
    'cells cut and pasted': (c) => paste(c, 0, { c: 8 }, true),
    'cells cut and pasted over themselves': (c) => paste(c, 0, { r: 15, c: 4 }, true),
    'cells cut and pasted on another sheet': (c) => paste(c, 0, { sheet: 1, c: 2 }, true),
    'cells copied with their formats': (c) => paste(c, 0, { c: 8 }, false),
    'cells pasted under a table, which takes them in': async (c) => {
      const clip = await c.client.call('xlsx.copy', 0, col(4))
      return c.client.call('xlsx.sheetOp', 0, { op: 'paste', range: col(0, 3), cells: clip.cells, from: { sheet: clip.sheet, r0: 10, c0: 4 }, grow: true })
    },
    'a value typed under a table, which takes it in': (c) => c.client.call('xlsx.set', 0, [{ r: 3, c: 0, input: 'long '.repeat(80) }], { grow: true }),
    'the header of a table cut and pasted with it': async (c) => {
      const clip = await c.client.call('xlsx.copy', 0, { r0: 0, c0: 0, r1: 2, c1: 1 })
      return c.client.call('xlsx.sheetOp', 0, { op: 'paste', range: { r0: 0, c0: 12, r1: 2, c1: 13 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true, clears: true })
    },
    fill: op({ op: 'fill', range: { ...col(4), r1: 60 }, src: col(4), dir: 'down' }),
    clear: op({ op: 'clear', range: col(4) }),
    sort: op({ op: 'sort', range: col(4), col: 4, desc: true }),
    'Replace all': (c) => c.client.call('xlsx.replace', 0, 'q', 'longer '),
    'the formats of a block painted': async (c) => c.client.call('xlsx.format', 0, col(6), { block: await c.client.call('xlsx.formats', 0, col(4)) }),
    'one format on a block': (c) => c.client.call('xlsx.format', 0, col(4), { i: true, border: 'all' }),
    'the widths of columns': op({ op: 'colWidth', c0: 1, c1: 9, px: 200 }),
    'the heights of rows': op({ op: 'rowHeights', rows: Array.from({ length: 60 }, (_, i) => [i * 2, i * 2, 30 + i]) }),
  }
  for (const [name, act] of Object.entries(acts)) test(name, () => sweep(table, ready, act, 'xlsx', name.includes('table, which takes') ? 2 : 1, name.includes('cut and pasted')), 120_000)
})

test('a formula cut with the header of a table says the name the column has once that is gone', async () => {
  const hub = new CollabHub()
  const file = await table()
  const [a, b] = [await join(hub, file, 'Ann'), await join(hub, file, 'Bob')]
  await settle([a, b])
  await a.client.call('xlsx.set', 0, [{ r: 0, c: 2, input: '=SUM(T[Sum])' }])
  const clip = await a.client.call('xlsx.copy', 0, { r0: 0, c0: 1, r1: 0, c1: 2 })
  await a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: { r0: 9, c0: 5, r1: 9, c1: 6 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 1 }, moved: true, clears: true })
  await held([a, b])
  for (const c of [a, b]) {
    const cell = (await c.client.call('xlsx.cell', 0, 9, 6))!
    expect([cell.formula, cell.value]).toEqual(['=SUM(T[Column1])', '3'])
    c.collab.close()
    c.client.destroy()
  }
})

describe('an edit of a presentation is there whole or not at all', () => {
  const file = async () => Bun.file(`${import.meta.dir}/../playground/public/samples/sample.pptx`) as unknown as Blob
  const box = { x: 40, y: 40, w: 200, h: 90 }
  const acts: Record<string, (c: Copy) => Promise<unknown>> = {
    'the text of a shape': async ({ client }) => {
      const shape = (await client.call('pptx.slide', 0)).els.find((e) => e.t === 'shape' && e.sid !== undefined && e.text) as { sid: number }
      return client.call('pptx.setText', 0, shape.sid, Array.from({ length: 30 }, (_, i) => ({ runs: [{ text: `line ${i} "${'x'.repeat(50)}"` }] })) as never)
    },
    'shapes put in': ({ client }) => client.call('pptx.shapes', 0, Array.from({ length: 20 }, () => ({ op: 'insert' as const, kind: 'rect' as const, box, text: 'a text '.repeat(9) }))),
    'shapes deleted': async ({ client }) => client.call('pptx.shapes', 0, (await client.call('pptx.slide', 0)).els.flatMap((e) => ('top' in e && e.top !== undefined ? [{ op: 'delete' as const, top: e.top as number }] : []))),
  }
  for (const [name, act] of Object.entries(acts)) test(name, () => sweep(file, async () => {}, act, 'pptx'), 120_000)
})

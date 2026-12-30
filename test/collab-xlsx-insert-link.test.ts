/** #413: links put in and typed in a shared room: the same in every copy, on the cells they were meant for */
import { expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { book, rows, unzip } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const file = () => book({ sheets: [{ name: 'Data', rows: rows([['c', 3], ['a', 1], ['b', 2]]) }, { name: 'Other', rows: rows([['x']]) }] })

async function open(hub: CollabHub, name: string, of: () => Promise<Blob> = file) {
  const client = await DocumentClient.open(await of(), { worker: false, name: 'a.xlsx' })
  const transport = new MemoryTransport(hub, () => 1)
  const collab = startCollab(client, { transport, room: 'x', user: { name } })
  return { client, transport, collab }
}
async function settle(cs: Collab[]) {
  for (let i = 0; i < 300; i++) {
    await sleep(10)
    const queues = cs.map((c) => c.session.idle())
    await Promise.all(queues)
    if (cs.every((c, k) => c.session.idle() === queues[k]) && cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}
type Opened = Awaited<ReturnType<typeof open>>
/** two edits made before either copy has heard of the other's; the hub takes that of `x` first, however busy the machine is */
async function crossed([x, doX]: [Opened, () => Promise<unknown>], [y, doY]: [Opened, () => Promise<unknown>]) {
  const free = [x, y].map((o) => {
    const send = o.transport.send.bind(o.transport)
    const kept: Parameters<typeof send>[0][] = []
    let made!: () => void
    const ready = new Promise<void>((r) => (made = r))
    o.transport.send = (m) => (kept.push(m), m.t === 'ops' && made())
    return { ready, go: () => ((o.transport.send = send), kept.forEach(send)) }
  })
  const done = Promise.all([doX(), doY()])
  await Promise.all(free.map((f) => f.ready))
  // (`x` hears of its own from the hub before that of `y` is let go)
  const was = x.collab.session.rev
  free[0].go()
  for (let i = 0; i < 2000 && x.collab.session.rev === was; i++) await sleep(1)
  free[1].go()
  await done
}
/** the cells of the first five rows: text, format and link of each */
const state = async (client: DocumentClient) => {
  await client.call('xlsx.load', 0)
  const wb = (client as any).engine.xlsx
  while (!wb.sheetsData.get(0)?.done) await sleep(2)
  const block = await client.call('xlsx.block', 0, 0, 5)
  const xfs = wb.styles.xfs
  const out: Record<string, string> = {}
  for (const row of block!.rows) for (const [c, text, st] of row.cells) out[`${row.r},${c}`] = `${text} ${xfs[st as number].css.textDecoration ?? '-'}`
  for (let r = 0; r < 5; r++)
    for (let c = 0; c < 3; c++) {
      const l = (await client.call('xlsx.cell', 0, r, c))?.links?.find((x) => x.from === 'file')
      if (l) out[`${r},${c}`] = `${out[`${r},${c}`]} ${l.href ?? l.location}`
    }
  return out
}
type C = DocumentClient
const cellAt = (r: number, c = 0) => ({ r0: r, c0: c, r1: r, c1: c })
const put = (x: C, r: number, to = 'https://site.test') => x.call('xlsx.sheetOp', 0, { op: 'link', range: cellAt(r), link: { to } })
const typed = (x: C, r: number, c: number, input: string) => x.call('xlsx.set', 0, [{ r, c, input, link: true }])

/** what two do at once, and what is on the sheet then where that does not hang on who was first */
const pairs: Record<string, [(a: C) => Promise<unknown>, (b: C) => Promise<unknown>, string?]> = {
  'a link and a row inserted above it': [(a) => put(a, 1), (b) => b.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 }), 'a underline https://site.test'],
  'a link and a sort that moves its row': [(a) => put(a, 1), (b) => b.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 0, c0: 0, r1: 2, c1: 1 }, col: 0 }), 'a underline https://site.test'],
  'a link and another on the same cell': [(a) => put(a, 1), (b) => put(b, 1, 'https://other.test')],
  'a link and text typed over the cell': [(a) => put(a, 1), (b) => typed(b, 1, 0, 'new'), 'new underline https://site.test'],
  'an address typed and a format given elsewhere': [(a) => typed(a, 3, 0, 'www.site.test'), (b) => b.call('xlsx.format', 0, cellAt(0), { color: '#ff0000' }), 'www.site.test underline https://www.site.test'],
  'a link taken off and the cell cleared': [(a) => a.call('xlsx.sheetOp', 0, { op: 'link', range: cellAt(1), link: null }), (b) => b.call('xlsx.sheetOp', 0, { op: 'clear', range: cellAt(1) })],
  // (the second merge takes the first one apart, whose last row the link is on)
  'a link on merged cells and a merge past it that takes them apart': [(a) => a.call('xlsx.sheetOp', 0, { op: 'link', range: { r0: 2, c0: 0, r1: 2, c1: 1 }, link: { to: 'https://site.test' } }), (b) => b.call('xlsx.sheetOp', 0, { op: 'merge', range: { r0: 0, c0: 2, r1: 1, c1: 2 } })],
  'a link to a sheet and that sheet renamed': [(a) => a.call('xlsx.sheetOp', 0, { op: 'link', range: cellAt(1), link: { at: 'Other!A1' } }), (b) => b.call('xlsx.bookOp', { op: 'rename', index: 1, name: 'New' }), 'a underline New!A1'],
}
for (const [name, [one, two, want]] of Object.entries(pairs))
  for (const first of [0, 1])
    test(`${name}, ${first ? 'the second' : 'the first'} heard of first; the first undone; saved`, async () => {
      const hub = new CollabHub()
      const a = await open(hub, 'Ann')
      const b = await open(hub, 'Bo')
      await settle([a.collab, b.collab])
      if (name.includes('taken off')) {
        await put(a.client, 1)
        await settle([a.collab, b.collab])
      }
      if (name.includes('merged cells')) {
        await a.client.call('xlsx.sheetOp', 0, { op: 'merge', range: { r0: 1, c0: 1, r1: 2, c1: 2 } })
        await settle([a.collab, b.collab])
      }
      const before = await state(a.client)
      const both: [Opened, () => Promise<unknown>][] = [[a, () => one(a.client)], [b, () => two(b.client)]]
      await crossed(both[first], both[1 - first])
      await settle([a.collab, b.collab])
      const now = await state(a.client)
      expect(await state(b.client)).toEqual(now)
      if (want) expect(Object.values(now)).toContain(want)
      const xml = async (c: C) => (await unzip((await c.call('save')) as Blob)).text('xl/worksheets/sheet1.xml')
      expect(await xml(a.client)).toBe(await xml(b.client))
      await a.client.call('xlsx.undo')
      await settle([a.collab, b.collab])
      const back = await state(a.client)
      expect(await state(b.client)).toEqual(back)
      // (what a sort of another moved since is not taken back, as a text typed there is not)
      // (nor is a link whose sheet another renamed since: Undo does not know it again, of a filled cell neither)
      const known = !name.includes('sort') && !(name.includes('renamed') && !first)
      if (want && known) expect(Object.values(back)).not.toContain(want)
      await b.client.call('xlsx.undo')
      await settle([a.collab, b.collab])
      expect(await state(b.client)).toEqual(await state(a.client))
      if (want && !name.includes('typed over') && known) expect(await state(a.client)).toEqual(before)
    }, 30_000)

/** a sheet with room for `room` links more */
const nearly = (room: number) => async () => {
  const many = Array.from({ length: 65_530 - room }, (_, i) => `<hyperlink ref="F${i + 1}" location="B2"/>`).join('')
  return book({ sheets: [{ name: 'Data', rows: rows([['c', 3], ['a', 1], ['b', 2]]), tail: `<hyperlinks>${many}</hyperlinks>` }] })
}
const block = (c: number, n: number) => ({ r0: 0, c0: c, r1: n - 1, c1: c })
const fill = (x: C, c: number, n: number, link: unknown = { to: 'https://site.test' }) => x.call('xlsx.sheetOp', 0, { op: 'link', range: block(c, n), link } as any)

/** two edits of which the sheet has room for one: [each, the links then with the first one first, with the second one first] */
const last: Record<string, [(a: C) => Promise<unknown>, (b: C) => Promise<unknown>, number, number]> = {
  'four links and four others': [(a) => fill(a, 7, 4), (b) => fill(b, 8, 4), 4, 4],
  'four links and two addresses typed': [(a) => fill(a, 7, 4), (b) => b.call('xlsx.set', 0, [3, 4].map((r) => ({ r, c: 0, input: 'www.one.test', link: true }))), 4, 2],
  'four links and a cell cleared that had one': [(a) => fill(a, 7, 4), (b) => b.call('xlsx.sheetOp', 0, { op: 'clear', range: block(5, 1) } as any), 3, 3],
  // (F1 filled to the right over G1:J1: four more)
  'four links and one filled into four cells': [(a) => fill(a, 11, 4), (b) => b.call('xlsx.sheetOp', 0, { op: 'fill', range: { r0: 0, c0: 5, r1: 0, c1: 9 }, dir: 'right' } as any), 8, 4],
  // (a fill and a paste are not refused, as they were not before: the links after it are)
  'four links and three pasted': [(a) => fill(a, 7, 4), (b) => b.call('xlsx.sheetOp', 0, { op: 'paste', range: block(9, 3), from: block(5, 3), cells: Array.from({ length: 3 }, () => [[1, 'x', 0, null, false, { link: { at: 'B2' } }]]) } as any), 7, 3],
}
for (const [name, [one, two, firstOne, firstTwo]] of Object.entries(last))
  for (const first of [0, 1])
    test(`a sheet nearly full of links: ${name}, ${first ? 'the second' : 'the first'} heard of first: one answer in every copy`, async () => {
      const hub = new CollabHub()
      const a = await open(hub, 'Ann', nearly(5))
      const b = await open(hub, 'Bo', nearly(5))
      await settle([a.collab, b.collab])
      const errors: string[] = []
      for (const x of [a, b]) x.collab.session.on('error', (e: Error) => errors.push(e.message))
      const both: [Opened, () => Promise<unknown>][] = [[a, () => one(a.client)], [b, () => two(b.client)]]
      await crossed(both[first], both[1 - first])
      await settle([a.collab, b.collab])
      const xml = async (c: C) => (await unzip((await c.call('save')) as Blob)).text('xl/worksheets/sheet1.xml')
      const [xa, xb] = [await xml(a.client), await xml(b.client)]
      expect(xa).toBe(xb)
      const n = xa.match(/<hyperlink /g)!.length - 65_525
      expect([firstOne, firstTwo]).toContain(n)
      expect(n).toBe(first ? firstTwo : firstOne)
      expect(errors).toEqual([])
      expect(await state(b.client)).toEqual(await state(a.client))
    }, 60_000)

test('links taken off come back by Undo while the sheet has room: not once others put links in meanwhile', async () => {
  const hub = new CollabHub()
  const a = await open(hub, 'Ann', nearly(5))
  const b = await open(hub, 'Bo', nearly(5))
  await settle([a.collab, b.collab])
  const xml = async (c: C) => (await unzip((await c.call('save')) as Blob)).text('xl/worksheets/sheet1.xml')
  const count = async () => {
    await settle([a.collab, b.collab])
    const [xa, xb] = [await xml(a.client), await xml(b.client)]
    expect(xa).toBe(xb)
    return xa.match(/<hyperlink /g)!.length
  }
  await fill(a.client, 5, 10, null)
  expect(await count()).toBe(65_515)
  await a.client.call('xlsx.undo')
  expect(await count()).toBe(65_525)
  await a.client.call('xlsx.redo')
  await settle([a.collab, b.collab])
  await fill(b.client, 7, 15)
  expect(await count()).toBe(65_530)
  await a.client.call('xlsx.undo')
  expect(await count()).toBe(65_530)
  // (a row put in above: what the step says goes along)
  await b.client.call('xlsx.undo')
  await settle([a.collab, b.collab])
  await fill(a.client, 5, 20, null)
  await settle([a.collab, b.collab])
  await b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 } as any)
  await settle([a.collab, b.collab])
  const left = await count()
  await fill(b.client, 8, 65_530 - left)
  expect(await count()).toBe(65_530)
  await a.client.call('xlsx.undo')
  expect(await count()).toBe(65_530)
}, 60_000)

for (const first of [0, 1])
  test(`two ranges linked at once and a link by another, ${first ? 'the second' : 'the first'} heard of first: the same in every copy; the two undone together`, async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann')
    const b = await open(hub, 'Bo')
    await settle([a.collab, b.collab])
    const two = () => a.client.call('xlsx.sheetOps', 0, [cellAt(0), cellAt(2)].map((range) => ({ op: 'link', range, link: { to: 'https://site.test' } })) as any, true)
    const both: [Opened, () => Promise<unknown>][] = [[a, two], [b, () => put(b.client, 1, 'https://other.test')]]
    await crossed(both[first], both[1 - first])
    await settle([a.collab, b.collab])
    const now = await state(a.client)
    expect(await state(b.client)).toEqual(now)
    expect([now['0,0'], now['1,0'], now['2,0']]).toEqual(['c underline https://site.test', 'a underline https://other.test', 'b underline https://site.test'])
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    const back = await state(a.client)
    expect(await state(b.client)).toEqual(back)
    expect([back['0,0'], back['1,0'], back['2,0']]).toEqual(['c -', 'a underline https://other.test', 'b -'])
  }, 30_000)

test('two ranges linked at once in a room, with room for one: neither gets it, in every copy', async () => {
  const hub = new CollabHub()
  const a = await open(hub, 'Ann', nearly(5))
  const b = await open(hub, 'Bo', nearly(5))
  await settle([a.collab, b.collab])
  const ops = [block(7, 4), block(9, 4)].map((range) => ({ op: 'link', range, link: { to: 'https://site.test' } }))
  await expect(a.client.call('xlsx.sheetOps', 0, ops as any, true)).rejects.toThrow('Too many links')
  await settle([a.collab, b.collab])
  for (const x of [a, b]) expect((await (await unzip((await x.client.call('save')) as Blob)).text('xl/worksheets/sheet1.xml')).match(/<hyperlink /g)!.length).toBe(65_525)
  expect(await state(b.client)).toEqual(await state(a.client))
}, 60_000)

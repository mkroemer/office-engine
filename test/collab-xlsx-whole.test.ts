/** whole columns in a room: named as such, they reach every row every copy has (#652) */
import { expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { COPY_LARGE } from '../src/core/xlsx/types'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { book } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const WHOLE = 1_048_575
const csv = new Blob(['id,amount\n' + Array.from({ length: 3000 }, (_, i) => `${i},1`).join('\n') + '\n'])

async function open(hub: CollabHub, name: string, params: { residentCells?: number; pageRows?: number } = {}, src = csv, fileName = 'a.csv') {
  const client = await DocumentClient.open(src, { worker: false, name: fileName, ...params })
  const transport = new MemoryTransport(hub, () => 1)
  return { client, transport, collab: startCollab(client, { transport, room: 'x', user: { name } }) }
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

const column = async (client: DocumentClient, c: number) => {
  await client.call('xlsx.load', 0)
  return client.call('xlsx.stats', 0, { r0: 0, c0: c, r1: WHOLE, c1: c })
}

test('a whole column cleared while the sheet of another copy is not read yet is cleared to its end there', async () => {
  const hub = new CollabHub()
  const a = await open(hub, 'Ann')
  const b = await open(hub, 'Bo')
  await settle([a.collab, b.collab])
  // (Ann clears before her rows are all in, too: the edit waits for them)
  await a.client.call('xlsx.sheetOp', 0, { op: 'clear', range: { r0: 0, c0: 1, r1: WHOLE, c1: 1 } })
  await settle([a.collab, b.collab])
  expect((await column(a.client, 1))!.count).toBe(0)
  expect((await column(b.client, 1))!.count).toBe(0)
  expect((await column(b.client, 0))!.count).toBe(3001)
})

test('a row inserted meanwhile does not end a whole column: what is at its end is cleared too', async () => {
  const hub = new CollabHub()
  const a = await open(hub, 'Ann')
  const b = await open(hub, 'Bo')
  await settle([a.collab, b.collab])
  for (const x of [a, b]) await x.client.call('xlsx.load', 0)
  b.transport.drop()
  await b.client.call('xlsx.sheetOp', 0, { op: 'clear', range: { r0: 0, c0: 1, r1: WHOLE, c1: 1 } })
  await a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 })
  await a.client.call('xlsx.set', 0, [{ r: 0, c: 1, input: 'new' }])
  await a.client.call('xlsx.set', 0, [{ r: 3001, c: 1, input: 'last' }])
  b.transport.connect()
  await settle([a.collab, b.collab])
  const [x, y] = [await column(a.client, 1), await column(b.client, 1)]
  expect(y).toEqual(x)
  expect(x!.count).toBe(0)
})

test('a CSV sheet is duplicated alike in every copy, one that has not read it too (#739)', async () => {
  const hub = new CollabHub()
  const a = await open(hub, 'Ann')
  const b = await open(hub, 'Bo')
  await settle([a.collab, b.collab])
  const res = await a.client.call('xlsx.bookOp', { op: 'duplicate', index: 0 })
  expect(res?.sheets?.map((s) => s.name)).toEqual(['a', 'a (2)'])
  await settle([a.collab, b.collab])
  for (const x of [a, b]) {
    await x.client.call('xlsx.load', 1)
    expect((await x.client.call('xlsx.stats', 1, { r0: 0, c0: 0, r1: WHOLE, c1: 1 }))!.count).toBe(6002)
  }
})

test('what cannot be duplicated is said to who asked in a room too', async () => {
  const hub = new CollabHub()
  const long = new Blob(['id,amount\n' + '1,1\n'.repeat(40_000)])
  const a = await open(hub, 'Ann', { residentCells: 1000, pageRows: 1024 }, long)
  await settle([a.collab])
  await a.client.call('xlsx.load', 0)
  await expect(a.client.call('xlsx.bookOp', { op: 'duplicate', index: 0 })).rejects.toThrow(COPY_LARGE)
})

test('the widths of many columns fitted at once are one step of Undo, and every copy has them (#721)', async () => {
  const hub = new CollabHub()
  const a = await open(hub, 'Ann')
  const b = await open(hub, 'Bo')
  await settle([a.collab, b.collab])
  /** how many columns of each copy have a width of their own, by the last layout it was told of */
  const seen = [a, b].map((x) => {
    const s = { n: 0 }
    x.client.on('collab:xlsx', (res) => res.layout && (s.n = res.layout.colInfo?.length ?? 0))
    return s
  })
  // (more than the history of a room has steps: every other column another width)
  const cols = Array.from({ length: 250 }, (_, c) => ({ c, px: c % 2 ? 90 : 120 }))
  const made = await a.client.call('xlsx.sheetOp', 0, { op: 'widen', cols })
  await settle([a.collab, b.collab])
  expect(made!.layout!.colInfo!.length).toBe(250)
  expect(seen[1].n).toBe(250)
  const undone = await a.client.call('xlsx.undo')
  await settle([a.collab, b.collab])
  expect(undone!.layout!.colInfo ?? []).toEqual([])
  expect(seen[1].n).toBe(0)
})

test('widths fitted while a column is put in elsewhere go to the columns they were measured for (#721)', async () => {
  const hub = new CollabHub()
  const a = await open(hub, 'Ann')
  const b = await open(hub, 'Bo')
  await settle([a.collab, b.collab])
  const insert = b.client.call('xlsx.sheetOp', 0, { op: 'insertCols', at: 0, n: 1 })
  const fit = a.client.call('xlsx.sheetOp', 0, { op: 'widen', cols: [{ c: 0, px: 90 }, { c: 1, px: 120 }] })
  await Promise.all([insert, fit])
  await settle([a.collab, b.collab])
  const widths = async (x: typeof a) => ((await x.client.call('xlsx.sheetOp', 0, { op: 'gridlines', show: true }))!.layout!.colInfo ?? []).map((c) => [c.min, c.max, c.w])
  const of = await widths(a)
  expect(of).toEqual([[1, 1, 90], [2, 2, 120]])
  expect(await widths(b)).toEqual(of)
})

/** the heights (pt) the saved file of a copy gives its rows, by row number */
async function heights(x: { client: DocumentClient }) {
  const xml = await (await ZipArchive.open(new BlobSource(await x.client.call('save')))).text('xl/worksheets/sheet1.xml')
  return Object.fromEntries([...xml.matchAll(/<row r="(\d+)"[^>]*? ht="([\d.]+)"/g)].map((m) => [m[1], +m[2]]))
}

const TAKE = { op: 'rowHeight', r0: 0, r1: WHOLE } as const

async function pair() {
  const hub = new CollabHub()
  const file = await book({ sheets: [{ name: 'S', rows: [1, 2, 3].map((r) => `<row r="${r}" ht="45" customHeight="1"><c r="A${r}"><v>${r}</v></c></row>`).join('') }] })
  const a = await open(hub, 'Ann', {}, file, 'a.xlsx')
  const b = await open(hub, 'Bo', {}, file, 'a.xlsx')
  await settle([a.collab, b.collab])
  return { a, b }
}

test('heights taken away while a row is put in elsewhere, or set by hand: every copy ends alike (#721)', async () => {
  const { a, b } = await pair()
  const insert = b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 })
  await Promise.all([insert, a.client.call('xlsx.sheetOp', 0, TAKE)])
  await settle([a.collab, b.collab])
  expect(await heights(a)).toEqual({})
  expect(await heights(b)).toEqual({})
  await a.client.call('xlsx.undo')
  await settle([a.collab, b.collab])
  expect(await heights(a)).toEqual({ 2: 45, 3: 45, 4: 45 })
  expect(await heights(b)).toEqual(await heights(a))
  // of the two, the one the hub has later wins: also where who takes them away has none to take as they ask
  for (const [first, none] of [['take', false], ['set', false], ['take', true], ['set', true]] as const) {
    if (none) await a.client.call('xlsx.sheetOp', 0, TAKE)
    else await a.client.call('xlsx.sheetOp', 0, { op: 'rowHeight', r0: 2, r1: 2, px: 40 })
    await settle([a.collab, b.collab])
    const take = () => a.client.call('xlsx.sheetOp', 0, TAKE)
    const set = () => b.client.call('xlsx.sheetOp', 0, { op: 'rowHeight', r0: 2, r1: 2, px: 80 })
    await Promise.all(first === 'take' ? [take(), set()] : [set(), take()])
    await settle([a.collab, b.collab])
    expect(await heights(b)).toEqual(await heights(a))
    expect((await heights(a))['3'] ?? 0).toBe(first === 'take' ? 60 : 0)
  }
})

test('Undo of heights taken away leaves a height another has set since (#721)', async () => {
  const { a, b } = await pair()
  await a.client.call('xlsx.sheetOp', 0, TAKE)
  await settle([a.collab, b.collab])
  await b.client.call('xlsx.sheetOp', 0, { op: 'rowHeight', r0: 1, r1: 1, px: 80 })
  await settle([a.collab, b.collab])
  await a.client.call('xlsx.undo')
  await settle([a.collab, b.collab])
  expect(await heights(a)).toEqual({ 1: 45, 2: 60, 3: 45 })
  expect(await heights(b)).toEqual(await heights(a))
})

test('heights are taken away in a sheet read by pages, and in one still being read (#721)', async () => {
  const rows = Array.from({ length: 5000 }, (_, i) => `${i},1`).join('\n')
  const client = await DocumentClient.open(new Blob([rows]), { worker: false, name: 'a.csv', residentCells: 1000, pageRows: 1024 })
  await client.call('xlsx.load', 0)
  await client.call('xlsx.sheetOp', 0, { op: 'rowHeight', r0: 4000, r1: 4000, px: 80 })
  const res = await client.call('xlsx.sheetOp', 0, TAKE)
  expect(res!.layout!.rowSizes).toEqual([])

  const file = await book({ sheets: [{ name: 'S', rows: Array.from({ length: 5000 }, (_, i) => `<row r="${i + 1}" ht="45" customHeight="1"><c r="A${i + 1}"><v>1</v></c></row>`).join('') }] })
  const fresh = await DocumentClient.open(file, { worker: false, name: 'a.xlsx' })
  // (asked before the sheet is read)
  const made = await fresh.call('xlsx.sheetOp', 0, TAKE)
  expect(made!.layout!.rowSizes).toEqual([])
})

test('heights of several ranges taken away as one step, the measured ones with it, are one Undo in a room (#411)', async () => {
  const { a, b } = await pair()
  // (the second of the ranges has no height to take away)
  const made = await a.client.call('xlsx.sheetOps', 0, [{ op: 'rowHeight', r0: 0, r1: 0 }, { op: 'rowHeight', r0: 2, r1: 2 }, { op: 'rowHeight', r0: 8, r1: 8 }], true)
  const step = made!.step ?? [...(made!.earlier ?? [])].reverse().find((x) => x.step !== undefined)?.step
  await a.client.call('xlsx.sheetOp', 0, { op: 'rowHeights', rows: [[0, 0, 80]], joins: step })
  await settle([a.collab, b.collab])
  expect(await heights(a)).toEqual({ 1: 60, 2: 45 })
  expect(await heights(b)).toEqual(await heights(a))
  await a.client.call('xlsx.undo')
  await settle([a.collab, b.collab])
  expect(await heights(a)).toEqual({ 1: 45, 2: 45, 3: 45 })
  expect(await heights(b)).toEqual(await heights(a))
})

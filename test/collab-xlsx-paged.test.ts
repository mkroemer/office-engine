/** a CSV that one copy of a room reads in pages and another holds whole, as who joined from a snapshot does (#1172) */
import { expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { WHOLE_REV } from '../src/collab/protocol'
import { DocumentClient } from '../src/core/worker/client'
import { RowPages } from '../src/core/xlsx/import'
import type { CellInput, FmtPatch, Range, SheetOp } from '../src/core/xlsx/types'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const ROWS = 3000
const csv = new Blob([Array.from({ length: ROWS }, (_, i) => `${(i * 7919) % ROWS},t${i}`).join('\n') + '\n'])

/** 100 rows a page, and room for 1,000 of the 3,000 rows */
const PAGED = { residentCells: 2000, pageRows: 100 }
/** what the server's snapshot of the room is, for who joins later */
const snapshot = DocumentClient.open(csv, { worker: false, name: 'a.csv', ...PAGED }).then((c) => c.call('save'))

async function join(hub: CollabHub, name: string, as: 'paged' | 'whole' | 'workbook') {
  const client = as === 'workbook' ? await DocumentClient.open(await snapshot, { worker: false, name: 'a.xlsx' }) : await DocumentClient.open(csv, { worker: false, name: 'a.csv', ...(as === 'paged' ? PAGED : {}) })
  const errors: string[] = []
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'x', user: { name }, digestDelay: 1e6 })
  collab.on('error', (e) => errors.push(e.message))
  await client.call('xlsx.load', 0)
  while (collab.status !== 'live') await sleep(1)
  return { client, collab, errors }
}
type Copy = Awaited<ReturnType<typeof join>>

async function sameDocument(...cs: Copy[]) {
  for (let i = 0; i < 500; i++) {
    await sleep(5)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(cs.map((c) => c.collab.session.rev)).size === 1) break
  }
  const digests = await Promise.all(cs.map((c) => c.client.direct('collab.digest')))
  expect(new Set(digests).size).toBe(1)
}
async function same(...cs: Copy[]) {
  await sameDocument(...cs)
  for (const c of cs) expect(c.errors).toEqual([])
}

const paged = async (c: Copy) => {
  let seen: boolean | undefined
  const off = c.client.on('xlsx:progress', (p) => (seen = !!p.paged))
  await c.client.call('xlsx.load', 0)
  off()
  return seen
}

async function pair() {
  const hub = new CollabHub()
  const a = await join(hub, 'Ann', 'paged')
  const b = await join(hub, 'Bo', 'workbook')
  await same(a, b)
  expect([await paged(a), await paged(b)]).toEqual([true, false])
  return { hub, a, b }
}

const all = { r0: 0, c0: 0, r1: ROWS - 1, c1: 1 }
for (const [what, op, whole] of [
  ['a row inserted', { op: 'insertRows', at: 1, n: 1 }, true],
  ['rows deleted', { op: 'deleteRows', at: 5, n: 2 }, true],
  ['a column inserted', { op: 'insertCols', at: 1, n: 1 }, true],
  ['a column deleted', { op: 'deleteCols', at: 0, n: 1 }, true],
  ['the whole sheet sorted', { op: 'sort', range: all, col: 0 }, true],
  ['more rows cleared than the pages hold', { op: 'clear', range: { ...all, r1: 2000 } }, true],
  ['a few rows sorted', { op: 'sort', range: { ...all, r1: 50 }, col: 0 }, false],
] as [string, SheetOp, boolean][])
  test(`${what} by who holds the sheet whole is done where it is read in pages`, async () => {
    const { a, b } = await pair()
    await a.client.call('xlsx.set', 0, [{ r: 2500, c: 1, input: 'typed before' }])
    await b.client.call('xlsx.sheetOp', 0, op)
    await b.client.call('xlsx.set', 0, [{ r: 1, c: 0, input: 'new' }])
    await same(a, b)
    expect(await paged(a)).toBe(!whole)
    // (and it goes on like any other sheet, Undo too)
    await a.client.call('xlsx.set', 0, [{ r: 2600, c: 0, input: 'typed after' }])
    await b.client.call('xlsx.undo')
    await b.client.call('xlsx.undo')
    await a.client.call('xlsx.undo')
    await same(a, b)
  })

test('rows and columns are refused to who reads the sheet in pages, before the room hears of it', async () => {
  const { hub, a, b } = await pair()
  for (const op of [{ op: 'insertRows', at: 1, n: 1 }, { op: 'deleteCols', at: 0, n: 1 }] as SheetOp[]) await expect(a.client.call('xlsx.sheetOp', 0, op)).rejects.toThrow('cannot be inserted or deleted')
  await same(a, b)
  expect((await hub.room('x')).seq).toBe(0)
})

test('a formula that reads more rows than there is room for is no reason to hold them all', async () => {
  const { a, b } = await pair()
  await b.client.call('xlsx.set', 0, [{ r: 0, c: 3, input: '=SUM(A1:A3000)' }, { r: 1, c: 3, input: '=SUM(A1:A10)' }])
  await same(a, b)
  expect(await paged(a)).toBe(true)
  const values = async (c: Copy) => [(await c.client.call('xlsx.cell', 0, 0, 3))?.value, (await c.client.call('xlsx.cell', 0, 1, 3))?.value]
  const sum = (n: number) => Array.from({ length: n }, (_, i) => (i * 7919) % ROWS).reduce((x, y) => x + y, 0)
  expect(await values(b)).toEqual([sum(3000), sum(10)].map(String))
  expect(await values(a)).toEqual(['#VALUE!', String(sum(10))])
  // (held whole for another reason, it has the value)
  await b.client.call('xlsx.sheetOp', 0, { op: 'clear', range: { ...all, c0: 1, r1: 2000 } })
  await same(a, b)
  expect(await paged(a)).toBe(false)
  expect(await values(a)).toEqual(await values(b))
})

test('a sheet duplicated by who holds it whole is duplicated where it is read in pages', async () => {
  const { a, b } = await pair()
  await b.client.call('xlsx.bookOp', { op: 'duplicate', index: 0 })
  await same(a, b)
  expect(await paged(a)).toBe(false)
})

test('rows that came into the history from a copy that read them in pages, and moved nowhere, still move nothing', async () => {
  const batch = (rev: number, seq: number) => ({ seq, site: 9, base: seq - 1, id: `old.${seq}`, rev, time: 0, ops: [{ t: 'sheet', id: `9.${seq}.x`, sheet: 'xl/worksheets/sheet1.xml', op: { op: 'insertRows', at: 1, n: 1 } }] })
  for (const [rev, rows] of [[WHOLE_REV - 1, ROWS], [WHOLE_REV, ROWS + 1]]) {
    const hub = new CollabHub({ loadLog: () => [batch(rev, 1)] })
    const a = await join(hub, 'Ann', 'paged')
    expect((await a.client.call('xlsx.sheetOp', 0, { op: 'gridlines', show: false }))!.layout!.rows).toBe(rows)
    expect(a.errors.length).toBe(rows === ROWS ? 1 : 0)
  }
})

test('cells merged lose their values where their rows are not in memory too, or nothing is merged', async () => {
  const open = (o: object) => DocumentClient.open(csv, { worker: false, name: 'a.csv', ...o })
  const cs = [await open(PAGED), await open({})]
  const shown = async (r0: number) => Promise.all(cs.map((c) => c.call('xlsx.copy', 0, { r0, c0: 0, r1: r0 + 2, c1: 1 }).then((x) => JSON.stringify(x.cells))))
  for (const c of cs) {
    await c.call('xlsx.load', 0)
    // (other rows are read: those merged are not among them any more)
    for (let r = 0; r < 1500; r += 100) await c.call('xlsx.cell', 0, r, 0)
    await c.call('xlsx.sheetOp', 0, { op: 'merge', range: { r0: 2400, c0: 0, r1: 2401, c1: 1 } })
  }
  const [a, b] = await shown(2400)
  expect(a).toBe(b)
  expect(a).not.toContain('t2401')
  // formulas that read the cells, and more rows than there is room for together: refused whole
  for (const [r, input] of ['=SUM(A401:A1002)', '=SUM(A1001:A1600)'].entries()) await cs[0].call('xlsx.set', 0, [{ r, c: 3, input }])
  const before = await shown(1000)
  await expect(cs[0].call('xlsx.sheetOp', 0, { op: 'merge', range: { r0: 1000, c0: 0, r1: 1001, c1: 1 } })).rejects.toThrow('More rows at once')
  expect(await shown(1000)).toEqual(before)
  expect((await cs[0].call('xlsx.sheetOp', 0, { op: 'gridlines', show: false }))!.layout!.merges).toHaveLength(1)
  await cs[0].call('xlsx.undo')
  await cs[0].call('xlsx.undo')
  expect(await cs[0].call('xlsx.cell', 0, 1, 3)).toBeUndefined()
})

test('cells that hold nothing are merged over more rows than an edit may keep in memory', async () => {
  const c = await DocumentClient.open(csv, { worker: false, name: 'a.csv', ...PAGED })
  await c.call('xlsx.load', 0)
  const merges = async (op: Partial<Extract<SheetOp, { op: 'merge' | 'unmerge' }>>) => (await c.call('xlsx.sheetOp', 0, { op: 'merge', range: all, ...op }))!.layout!.merges
  expect(await merges({ range: { r0: 0, c0: 3, r1: ROWS - 1, c1: 3 } })).toHaveLength(1)
  expect(await merges({ range: { r0: 0, c0: 4, r1: ROWS - 1, c1: 5 }, mode: 'across' })).toHaveLength(ROWS + 1)
  // (column B keeps its first text and loses the others: those rows have to be in memory, and are too many)
  await expect(merges({ range: { r0: 0, c0: 1, r1: ROWS - 1, c1: 1 } })).rejects.toThrow('Edited rows stay in memory')
  expect((await c.call('xlsx.cell', 0, ROWS - 1, 1))!.value).toBe(`t${ROWS - 1}`)
  // (one row of them holds something in column C)
  await c.call('xlsx.set', 0, [{ r: 2500, c: 2, input: 'lost' }])
  await merges({ range: { r0: 0, c0: 2, r1: ROWS - 1, c1: 2 } })
  expect((await c.call('xlsx.cell', 0, 2500, 2))?.value ?? '').toBe('')
  c.destroy()
})

test('what goes through the sheet page by page while it is made whole counts every row', async () => {
  const pages = RowPages.prototype as unknown as { fromFile: (p: number) => Promise<unknown> }
  const { fromFile } = pages
  pages.fromFile = async function (p) {
    await sleep(1)
    return fromFile.call(this, p)
  }
  try {
    for (const read of [
      (c: DocumentClient) => c.call('xlsx.stats', 0, { r0: 0, c0: 0, r1: ROWS + 5, c1: 1 }).then((s) => s.count),
      (c: DocumentClient) => c.call('xlsx.findPart', 0, 't', {}, {}).then((s) => s.total * 2),
    ]) {
      const { a, b } = await pair()
      const counted = read(a.client)
      await sleep(5)
      await b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 5, n: 1 })
      expect(await counted).toBe(2 * ROWS)
      await same(a, b)
      expect(await paged(a)).toBe(false)
    }
  } finally {
    pages.fromFile = fromFile
  }
})

type Step = { who: 0 | 1; op?: SheetOp; cell?: CellInput; bold?: [Range, FmtPatch]; copy?: [Range, Range]; replace?: string; call?: 'xlsx.undo' | 'xlsx.redo'; wait: boolean; settle: boolean }

function steps(seed: number): Step[] {
  let x = seed * 2654435761
  const n = (m: number) => ((x = Math.imul(x ^ (x >>> 15), 2246822519) + 0x9e3779b9) >>> 0) % m
  return Array.from({ length: 12 }, () => {
    const r0 = n(ROWS)
    const range = { r0, c0: n(3), r1: Math.min(ROWS + 5, r0 + [0, 3, 150, 2200][n(4)]), c1: 2 }
    const columns = { ...range, r0: 0, r1: 1_048_575 }
    const ops: SheetOp[] = [
      { op: 'clear', range }, { op: 'sort', range: { ...range, c0: 0 }, col: n(2), desc: !!n(2) }, { op: 'fill', range: { ...range, r1: r0 + 4 }, dir: 'down' },
      { op: 'insertRows', at: r0, n: 1 + n(3) }, { op: 'deleteRows', at: r0, n: 1 + n(120) }, { op: 'insertCols', at: n(3), n: 1 }, { op: 'deleteCols', at: n(3), n: 1 },
      { op: 'rowHeight', r0, r1: r0 + 2, px: 40 }, { op: 'hideRows', a: r0, b: r0 + n(20), hidden: !!n(2) },
      { op: 'clear', range: columns }, { op: 'merge', range: { ...range, r1: r0 + 1 } }, { op: 'unmerge', range },
      { op: 'filter', range: n(3) ? { ...range, c0: 0 } : null }, { op: 'filterBy', col: n(2), shown: n(3) ? ['7', '70', `${r0}`, 't1', ''] : null },
    ]
    const k = n(27)
    const what: Partial<Step> =
      k < ops.length ? { op: ops[k] }
        : k < 18 ? { cell: { r: r0, c: n(4), input: ['x', '7', `=A${r0 + 2}*2`, `=SUM(A${r0 + 1}:A${r0 + 1 + n(2500)})`][n(4)] } }
          : k < 20 ? { bold: [n(2) ? range : columns, n(4) ? { b: !!n(3) } : { clear: true }] }
            : k < 22 ? { copy: [{ r0: n(ROWS - 4), c0: 0, r1: 0, c1: 1 }, range] }
              : k === 22 ? { replace: `t${n(30)}` }
                : { call: k < 25 ? 'xlsx.undo' : 'xlsx.redo' }
    return { who: n(2) as 0 | 1, ...what, wait: n(3) > 0, settle: !n(3) }
  })
}

async function made({ client }: Copy, s: Step) {
  if (s.op) await client.call('xlsx.sheetOp', 0, s.op)
  else if (s.cell) await client.call('xlsx.set', 0, [s.cell])
  else if (s.bold) await client.call('xlsx.format', 0, ...s.bold)
  else if (s.replace) await client.call('xlsx.replace', 0, s.replace, 'z')
  else if (s.call) await client.call(s.call)
  else if (s.copy) {
    const [from, range] = s.copy
    const { cells } = await client.call('xlsx.copy', 0, { ...from, r1: from.r0 + 3 })
    await client.call('xlsx.sheetOp', 0, { op: 'paste', range, cells, from: { sheet: 'xl/worksheets/sheet1.xml', r0: from.r0, c0: 0 } })
  }
}

/** what is wrong after `list`: nothing, or what is not the same */
async function wrong(list: Step[], first: Parameters<typeof join>[2], second: Parameters<typeof join>[2]): Promise<string | undefined> {
  const hub = new CollabHub()
  const both = [await join(hub, 'Ann', first), await join(hub, 'Bo', second)]
  try {
    for (const s of list) {
      // (what is refused to who asks for it is no fault)
      const done = made(both[s.who], s).catch(() => {})
      if (s.wait) await done
      if (s.settle) await sameDocument(...both)
    }
    // (some operations come to nothing in every copy, and each says so: a sort of what another has just merged)
    await sameDocument(...both)
  } catch (e) {
    return (e as Error).message
  } finally {
    for (const c of both) c.collab.close(), c.client.destroy()
  }
}

const SEEDS = Number(process.env.PAGED_SEEDS ?? 25)
test(`the copies are the same after any edits of the two (${SEEDS} runs)`, async () => {
  const from = Number(process.env.PAGED_FROM ?? 1)
  for (let seed = from; seed < from + SEEDS; seed++) {
    const as = [process.env.PAGED_NONE ? 'whole' : 'paged', seed % 3 ? 'workbook' : 'whole'] as const
    let list = steps(seed)
    if (!(await wrong(list, ...as))) continue
    // (the steps it takes, for who reads it)
    for (let i = list.length - 1; i >= 0; i--) {
      const less = list.filter((_, j) => j !== i)
      if (await wrong(less, ...as)) list = less
    }
    throw new Error(`seed ${seed} (${as.join(', ')}): ${await wrong(list, ...as)}\n${list.map((s) => JSON.stringify(s)).join('\n')}`)
  }
}, 120_000 + SEEDS * 500)

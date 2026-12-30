/**
 * The filter of a table hides rows as the sheet's own does (#532): a command on a selection leaves them as they are,
 * and `SUBTOTAL` leaves them out.
 */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { listFor } from '../src/core/xlsx/filtered'
import { book, cell, openBook, type Opened } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

interface Table {
  ref: string
  columns: string[]
  /** the ref of its `<autoFilter>`; left out: it has none */
  filter?: string
  /** its last row is a totals row */
  totals?: boolean
}

type Cells = Record<string, string | number | { f: string }>

/** a sheet with `cells`, the rows of `hidden` (as the file numbers them), its tables and its own filter */
function workbook(cells: Cells, hidden: number[], tables: Table[], own = '') {
  const rows = new Map<number, [number, string][]>()
  for (const [ref, v] of Object.entries(cells)) {
    const [, letters, row] = /^([A-Z]+)(\d+)$/.exec(ref)!
    const list = rows.get(Number(row)) ?? []
    list.push([letters.charCodeAt(0), cell(ref, v)])
    rows.set(Number(row), list)
  }
  for (const r of hidden) if (!rows.has(r)) rows.set(r, [])
  const xml = [...rows].sort((a, b) => a[0] - b[0]).map(([r, list]) => `<row r="${r}"${hidden.includes(r) ? ' hidden="1"' : ''}>${list.sort((a, b) => a[0] - b[0]).map((x) => x[1]).join('')}</row>`).join('')
  const rels = tables.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/table" Target="../tables/table${i + 1}.xml"/>`).join('')
  return book({
    sheets: [{ name: 'Data', rows: xml, tail: (own ? `<autoFilter ref="${own}"/>` : '') + (tables.length ? `<tableParts count="${tables.length}">${tables.map((_, i) => `<tablePart r:id="rId${i + 1}"/>`).join('')}</tableParts>` : '') }],
    types: tables.map((_, i) => `<Override PartName="/xl/tables/table${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`).join(''),
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`,
      ...Object.fromEntries(
        tables.map((t, i) => [
          `xl/tables/table${i + 1}.xml`,
          `<table xmlns="${NS}" id="${i + 1}" name="List_${i + 1}" displayName="List_${i + 1}" ref="${t.ref}"${t.totals ? ' totalsRowCount="1"' : ''}>${t.filter ? `<autoFilter ref="${t.filter}"/>` : ''}<tableColumns count="${t.columns.length}">${t.columns.map((c, j) => `<tableColumn id="${j + 1}" name="${c}"/>`).join('')}</tableColumns></table>`,
        ]),
      ),
    },
  })
}

/** the table of the issue: rows 3 and 5 filtered out */
const FRUIT: Cells = Object.fromEntries(
  [['Fruit', 'Color', 'Qty'], ['Apple', 'Red', 3], ['Banana', 'Yellow', 12], ['Cherry', 'Red', 40], ['Lemon', 'Yellow', 5], ['Lime', 'Red', 7]].flatMap((row, r) => row.map((v, c) => [`${'ABC'[c]}${r + 1}`, v])),
)
const COLUMNS = ['Fruit', 'Color', 'Qty']
const fruit = async (table: Partial<Table> = { filter: 'A1:C6' }, more: Cells = {}) => openBook(await workbook({ ...FRUIT, ...more }, [3, 5], [{ ref: 'A1:C6', columns: COLUMNS, ...table }]))

const op = (o: Opened, x: unknown) => o.engine.call('xlsx.sheetOp', [0, x]) as Promise<any>
/** the cells of a column in the rows `from` to `to`, as the file numbers them */
const col = (o: Opened, c: number, from = 2, to = 6) => Promise.all(Array.from({ length: to - from + 1 }, (_, i) => o.shown(0, from + i - 1, c)))
const range = (r0: number, c0: number, r1: number, c1: number) => ({ r0, c0, r1, c1 })
const QTY = range(1, 2, 5, 2)

describe('a filtered table: a command on a selection leaves the rows it hides as they are (#532)', () => {
  test('fill down, clear and replace', async () => {
    const o = await fruit()
    expect((await op(o, { op: 'fill', range: QTY, dir: 'down' })).skipped).toEqual([[2, 2], [4, 4]])
    expect(await col(o, 2)).toEqual(['3', '12', '3', '5', '3'])
    await o.engine.call('xlsx.undo', [])
    await op(o, { op: 'clear', range: QTY })
    expect(await col(o, 2)).toEqual(['', '12', '', '5', ''])
    expect(await o.engine.call('xlsx.replace', [0, 'Yellow', 'Green', {}])).toBeNull()
    expect(await col(o, 1)).toEqual(['Red', 'Yellow', 'Red', 'Yellow', 'Red'])
  })

  test('copy, formats, a pasted block, a merge and a sort', async () => {
    const o = await fruit()
    expect(((await o.engine.call('xlsx.copy', [0, range(0, 0, 3, 1)])) as any).text).toBe('Fruit\tColor\nApple\tRed\nCherry\tRed')
    expect((await o.engine.call('xlsx.format', [0, QTY, { b: true }]) as any).skipped).toEqual([[2, 2], [4, 4]])
    await op(o, { op: 'paste', range: range(1, 2, 3, 2), cells: [[[0, 1, 0]], [[0, 2, 0]], [[0, 3, 0]]], from: { sheet: '', r0: 1, c0: 2 } })
    expect(await col(o, 2)).toEqual(['1', '12', '2', '5', '3'])
    await op(o, { op: 'sort', range: range(1, 0, 5, 2), col: 2, desc: true })
    expect(await col(o, 2)).toEqual(['3', '12', '2', '5', '1'])
    // beside the table: what a row it hides holds there would be dropped by a merge
    const beside = await fruit(undefined, { E3: 'kept' })
    await expect(op(beside, { op: 'merge', range: range(1, 4, 3, 4) })).rejects.toThrow('Rows the filter hides hold data')
  })

  test('a filter with no criteria over rows hidden by hand is a filter; a table without one leaves them to the commands', async () => {
    const listed = await fruit({ filter: 'A1:C6' })
    await op(listed, { op: 'clear', range: QTY })
    expect(await col(listed, 2)).toEqual(['', '12', '', '5', ''])
    const plain = await fruit({})
    await op(plain, { op: 'clear', range: QTY })
    expect(await col(plain, 2)).toEqual(['', '', '', '', ''])
  })

  test('SUBTOTAL(9) counts a row hidden by hand in a table without a filter, SUBTOTAL(109) does not', async () => {
    const totals = { E1: { f: 'SUBTOTAL(9,C2:C6)' }, E2: { f: 'SUBTOTAL(109,C2:C6)' }, E4: { f: 'SUBTOTAL(9,List_1[Qty])' } }
    const read = async (o: Opened) => {
      // (computed again)
      await o.set(0, 'C2', '3')
      return Promise.all([0, 1, 3].map((r) => o.shown(0, r, 4)))
    }
    expect(await read(await fruit({}, totals))).toEqual(['67', '50', '67'])
    expect(await read(await fruit({ filter: 'A1:C6' }, totals))).toEqual(['50', '50', '50'])
  })

  test('the filter moves with its table: rows and columns inserted and deleted, undo, the sheet renamed or duplicated', async () => {
    const o = await fruit()
    const filters = (res: any) => res.layout.tableFilters
    expect(filters(await op(o, { op: 'insertRows', at: 0, n: 2 }))).toEqual([range(2, 0, 7, 2)])
    expect(filters(await op(o, { op: 'insertCols', at: 0, n: 1 }))).toEqual([range(2, 1, 7, 3)])
    expect(filters(await op(o, { op: 'insertRows', at: 4, n: 1 }))).toEqual([range(2, 1, 8, 3)])
    await op(o, { op: 'clear', range: range(3, 3, 8, 3) })
    // (rows 3 and 5 of the file are 5 and 8 now, the row inserted among them empty)
    expect(await col(o, 3, 4, 9)).toEqual(['', '', '12', '', '5', ''])
    await o.engine.call('xlsx.undo', [])
    expect(filters(await op(o, { op: 'deleteRows', at: 4, n: 1 }))).toEqual([range(2, 1, 7, 3)])
    expect(filters(await o.engine.call('xlsx.undo', []))).toEqual([range(2, 1, 8, 3)])
    for (let i = 0; i < 3; i++) await o.engine.call('xlsx.undo', [])
    expect(filters(await op(o, { op: 'hideRows', a: 20, b: 20, hidden: false }))).toEqual([range(0, 0, 5, 2)])
    await o.engine.call('xlsx.bookOp', [{ op: 'rename', index: 0, name: 'Fruit' }])
    expect((await op(o, { op: 'clear', range: QTY })).skipped).toEqual([[2, 2], [4, 4]])
    expect(await col(o, 2)).toEqual(['', '12', '', '5', ''])
    await o.engine.call('xlsx.undo', [])
    // a copy of the sheet has a table of its own, filtered as the first one
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0, name: 'Copy' }])
    await o.load(1)
    await o.engine.call('xlsx.sheetOp', [1, { op: 'clear', range: QTY }])
    expect(((await o.engine.call('xlsx.block', [1, 1, 6])) as any).rows.map((r: any) => r.cells.find((c: any) => c[0] === 2)?.[1] ?? '')).toEqual(['', '12', '', '5', ''])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'clear', range: QTY }])
    expect(await col(o, 2)).toEqual(['', '12', '', '5', ''])
  })
})

describe('several filtered lists on one sheet (#532)', () => {
  // the sheet's filter on A1:A4, a table under it on C6:D9 and one beside that on F6:G12, each with a row hidden; row 5
  // hidden by hand, in none of them
  const HIDDEN = [3, 5, 8, 11]
  const lists = async (more: Cells = {}) => {
    const cells: Cells = {}
    for (let r = 1; r <= 13; r++) for (const c of 'ACDFG') cells[`${c}${r}`] = r
    Object.assign(cells, { C6: 'a', D6: 'b', F6: 'c', G6: 'd' }, more)
    return openBook(await workbook(cells, HIDDEN, [{ ref: 'C6:D9', columns: ['a', 'b'], filter: 'C6:D9' }, { ref: 'F6:G12', columns: ['c', 'd'], filter: 'F6:G12' }], 'A1:A4'))
  }

  test('a row one of them hides is hidden for every column of a selection', async () => {
    const o = await lists()
    const res = await op(o, { op: 'clear', range: range(0, 0, 12, 3) })
    expect(res.skipped).toEqual([[2, 2], [7, 7], [10, 10]])
    expect(await col(o, 0, 1, 13)).toEqual(['', '', '3', '', '', '', '', '8', '', '', '11', '', ''])
  })

  test('a block is refused where it would reach what is below the list it starts in', async () => {
    // four lines in the columns of T1 from its row 7: rows 7, 9, 10 (below it), 12
    const block = { op: 'paste', range: range(6, 2, 9, 2), cells: [[[0, 1, 0]], [[0, 2, 0]], [[0, 3, 0]], [[0, 4, 0]]], from: { sheet: '', r0: 6, c0: 2 } }
    const o = await lists({ C11: '', C12: 999 })
    await expect(op(o, block)).rejects.toThrow('cells below the list that hold data')
    // the same from the column of the longer table: its filter reaches row 12
    await op(o, { ...block, range: range(6, 5, 9, 5) })
    expect(await col(o, 5, 7, 12)).toEqual(['1', '8', '2', '3', '11', '4'])
    // and the lines of a pasted text
    await expect(o.engine.call('xlsx.set', [0, [6, 8, 9, 11].map((r) => ({ r, c: 2, input: '1' })), { around: true }])).rejects.toThrow('cells below the list')
  })
})

describe('a filtered table in a shared session (#532)', () => {
  const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
  async function settle(cs: Collab[]) {
    for (let i = 0; i < 300; i++) {
      await sleep(10)
      await Promise.all(cs.map((c) => c.session.idle()))
      if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }

  test('a fill made while the other inserts rows leaves the hidden rows, in every copy', async () => {
    const blob = await workbook(FRUIT, [3, 5], [{ ref: 'A1:C6', columns: COLUMNS, filter: 'A1:C6' }])
    const hub = new CollabHub()
    const join = async (name: string) => {
      const client = await DocumentClient.open(blob, { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(20)
      const transport = new MemoryTransport(hub, () => 0)
      return { client, transport, collab: startCollab(client, { transport, room: 'tables', user: { name } }) }
    }
    const a = await join('Ann')
    const b = await join('Bo')
    await settle([a.collab, b.collab])
    b.transport.drop()
    await a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 2 })
    await settle([a.collab])
    await b.client.call('xlsx.sheetOp', 0, { op: 'fill', range: QTY, dir: 'down' })
    b.transport.connect()
    await settle([a.collab, b.collab])
    const qty = async (x: typeof a) => (await x.client.call('xlsx.block', 0, 3, 8)).rows.map((r) => r.cells.find((c) => c[0] === 2)?.[1] ?? '')
    expect(await qty(a)).toEqual(['3', '12', '3', '5', '3'])
    expect(await qty(b)).toEqual(['3', '12', '3', '5', '3'])
    // the filter is where the table is now, for both
    await a.client.call('xlsx.sheetOp', 0, { op: 'clear', range: range(3, 2, 7, 2) })
    await settle([a.collab, b.collab])
    expect(await qty(b)).toEqual(['', '12', '', '5', ''])
    for (const x of [a, b]) x.collab.close(), x.client.destroy()
  })
})

describe('the range of a table\'s filter, and which of several lists a block goes through', () => {
  test('a row inserted above the totals row is in the filter; one inserted elsewhere moves it as before', async () => {
    const refs = async (o: Opened) => {
      const xml = await (await o.save()).text('xl/tables/table1.xml')
      return [/<table [^>]*? ref="([^"]*)"/.exec(xml)![1], /<autoFilter ref="([^"]*)"/.exec(xml)![1]]
    }
    const open = () => fruit({ filter: 'A1:C5', totals: true })
    let o = await open()
    await op(o, { op: 'insertRows', at: 5, n: 2 })
    expect(await refs(o)).toEqual(['A1:C8', 'A1:C7'])
    await o.engine.call('xlsx.undo', [])
    expect(await refs(o)).toEqual(['A1:C6', 'A1:C5'])
    o = await open()
    await op(o, { op: 'insertRows', at: 6, n: 1 })
    expect(await refs(o)).toEqual(['A1:C6', 'A1:C5'])
    await op(o, { op: 'insertRows', at: 2, n: 1 })
    expect(await refs(o)).toEqual(['A1:C7', 'A1:C6'])
    // a filter that ended higher up is left there
    o = await fruit({ filter: 'A1:C4', totals: true })
    await op(o, { op: 'insertRows', at: 5, n: 1 })
    expect(await refs(o)).toEqual(['A1:C7', 'A1:C4'])
  })

  test('the list is the same whatever order the tables are in', () => {
    const short = range(0, 1, 4, 2)
    const long = range(0, 7, 99, 7)
    const below = range(20, 0, 30, 3)
    for (const all of [[short, long, below], [below, long, short], [long, short, below]]) {
      // from A2 into B: beside both, over the columns of the short one
      expect(listFor(all, 1, 0, 1)).toBe(short)
      // beside both, over neither: the one that ends first
      expect(listFor(all, 1, 4, 5)).toBe(short)
      expect(listFor(all, 1, 7, 7)).toBe(long)
      expect(listFor(all, 10, 0, 1)).toBe(long)
      expect(listFor([short, below], 10, 0, 1)).toBe(below)
      expect(listFor(all, 100, 0, 9)).toBeUndefined()
    }
  })

  test('a block pasted beside two lists does not go over what stands below the one it reaches into', async () => {
    const cells: Cells = { B1: 'x', C1: 'y', B2: 1, B3: 2, B4: 3, B5: 4, B7: 'TOTAL', H1: 'z', H2: 1 }
    const near = { ref: 'B1:C5', filter: 'B1:C5', columns: ['x', 'y'] }
    const far = { ref: 'H1:H50', filter: 'H1:H50', columns: ['z'] }
    const block = Array.from({ length: 5 }, (_, i) => [[0, 10 + i, 0], [0, 20 + i, 0]])
    for (const tables of [[near, far], [far, near]]) {
      const o = await openBook(await workbook(cells, [3], tables))
      await expect(op(o, { op: 'paste', range: range(1, 0, 1, 0), cells: block, from: { sheet: '', r0: 30, c0: 0 } })).rejects.toThrow('below the list')
      expect(await o.shown(0, 6, 1)).toBe('TOTAL')
    }
  })
})

/**
 * SUBTOTAL, and AGGREGATE with the options 0 to 3, leave out the cells that are such totals themselves (#1236): a total over
 * a column with subtotals in it counts each row once, whether the subtotals are read from a file (`_xlfn.AGGREGATE`) or typed.
 */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { at, book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

const open = async (grid: (CellSpec | null)[][], other: (CellSpec | null)[][] = [], tail = '') => openBook(await book({ sheets: [{ name: 'S', rows: rows(grid), tail }, { name: 'T', rows: rows(other) }] }))
const shown = (o: Opened, ...refs: string[]) => Promise.all(refs.map((ref) => o.shown(0, at(ref).r, at(ref).c)))
const op = (o: Opened, change: object) => o.engine.call('xlsx.sheetOp', [0, change as never])
const type = async (o: Opened, cells: Record<string, string>) => {
  for (const [ref, input] of Object.entries(cells)) await o.set(0, ref, input)
}
/** 1, 2 and their total, 3, 4 and theirs, in column A; what `f` says a total over A(from) to A(to) is */
const column = (f: (from: number, to: number) => string): (CellSpec | null)[][] => [[1], [2], [{ f: f(1, 2), v: 3 }], [3], [4], [{ f: f(4, 5), v: 7 }]]
const AGG = (from: number, to: number) => `_xlfn.AGGREGATE(9,3,A${from}:A${to})`

describe('totals over totals', () => {
  test('of a file: each row counts once, in a sum, an average and a count', async () => {
    const o = await open(column(AGG))
    await type(o, { A1: '11', C1: '=SUBTOTAL(9,A1:A6)', C2: '=AGGREGATE(9,3,A1:A6)', C3: '=SUBTOTAL(1,A1:A6)', C4: '=AGGREGATE(1,0,A1:A6)', C5: '=SUBTOTAL(3,A1:A6)', C6: '=AGGREGATE(4,1,A1:A6)' })
    expect(await shown(o, 'A3', 'C1', 'C2', 'C3', 'C4', 'C5', 'C6')).toEqual(['13', '20', '20', '5', '5', '4', '11'])
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, 'C1', 'C2')).toEqual(['20', '20'])
  })

  test('typed, in a longer formula, in small letters, with and without the prefix; what is saved says it', async () => {
    for (const total of ['=AGGREGATE(9,3,A1:A2)', '=aggregate(9, 3, A1:A2)', '=_xlfn.AGGREGATE(9,3,A1:A2)', '=ROUND(AGGREGATE(9,3,A1:A2),0)', '=0+AGGREGATE (9,3,A1:A2)', '=SUBTOTAL(9,A1:A2)', '=-SUBTOTAL(9,A1:A2)']) {
      const o = await open([[1], [2], [null], [null], ['none']])
      await type(o, { A3: total, A4: '5', C1: '=SUBTOTAL(9,A1:A6)' })
      expect([total, ...(await shown(o, 'C1'))]).toEqual([total, '8'])
      expect(await (await o.save()).text('xl/worksheets/sheet1.xml')).toContain('<f>SUBTOTAL(9,A1:A6)</f><v>8</v>')
    }
  })

  test('the options 4 to 7 count them, and so does SUM; a name that only ends like one is no total', async () => {
    const o = await open(column(AGG))
    await type(o, { A1: '11', C1: '=AGGREGATE(9,4,A1:A6)', C2: '=AGGREGATE(9,6,A1:A6)', C3: '=SUM(A1:A6)' })
    expect(await shown(o, 'C1', 'C2', 'C3')).toEqual(['40', '40', '40'])
    const named = await openBook(await book({ names: '<definedName name="My.AGGREGATE">_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)</definedName>', sheets: [{ name: 'S', rows: rows([[1], [{ f: 'My.AGGREGATE(A1)' }]]) }] }))
    await type(named, { C1: '=SUBTOTAL(9,A1:A2)' })
    expect(await shown(named, 'C1')).toEqual(['3'])
  })

  test('a shared formula, another sheet, a union of ranges', async () => {
    const grid: (CellSpec | null)[][] = [[1, 10], [2, 20], [{ f: '_xlfn.AGGREGATE(9,3,A1:A2)', v: 3, shared: { si: 0, ref: 'A3:B3' } }, { f: '', v: 30, shared: { si: 0 } }]]
    const o = await open(grid, grid)
    await o.load(1)
    await type(o, { D1: '=SUBTOTAL(9,A1:B3)', D2: '=SUBTOTAL(9,T!A1:B3)', D3: '=AGGREGATE(9,3,(A1:A3,B2:B3))' })
    expect(await shown(o, 'D1', 'D2', 'D3')).toEqual(['33', '33', '23'])
  })

  test('rows hidden by hand and by a filter are left out as before', async () => {
    const o = await open([['Qty'], ...column(AGG).map((r) => r.map((x) => (typeof x === 'object' && x && 'f' in x ? { ...x, f: x.f!.replace(/A(\d)/g, (_, n) => `A${Number(n) + 1}`) } : x)))])
    await type(o, { C1: '=SUBTOTAL(9,A2:A7)', C2: '=SUBTOTAL(109,A2:A7)', C3: '=AGGREGATE(9,3,A2:A7)', C4: '=AGGREGATE(9,2,A2:A7)' })
    await op(o, { op: 'hideRows', a: 1, b: 1, hidden: true })
    expect(await shown(o, 'C1', 'C2', 'C3', 'C4')).toEqual(['10', '9', '9', '10'])
    await op(o, { op: 'hideRows', a: 1, b: 1, hidden: false })
    await op(o, { op: 'filter', range: { r0: 0, c0: 0, r1: 6, c1: 0 } })
    await op(o, { op: 'filterBy', col: 0, shown: ['1', '3', '7'] })
    expect((await shown(o, 'C1'))[0]).toBe('4')
  })

  test('a cell that becomes a total, and one that is none any more', async () => {
    const o = await open([[1], [2], [3], [4]])
    await type(o, { C1: '=SUBTOTAL(9,A1:A4)', A3: '=AGGREGATE(9,3,A1:A2)' })
    expect(await shown(o, 'C1')).toEqual(['7'])
    await type(o, { A3: '3' })
    expect(await shown(o, 'C1')).toEqual(['10'])
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, 'C1')).toEqual(['7'])
  })

  test('a list made with SUBTOTAL or AGGREGATE is no total: what it fills is added as before', async () => {
    const five = [[1], [2], [3], [4], [5]]
    // (the total over what C1 fills; one that calls SUBTOTAL has its first cell left out, as it had)
    for (const [list, sum, total] of [
      ['=FILTER(A1:A5,SUBTOTAL(103,OFFSET(A1,ROW(A1:A5)-1,0)))', '15', '14'], ['=A1:A5*SUBTOTAL(9,A1:A5)', '225', '210'], ['=FILTER(A1:A5,A1:A5>SUBTOTAL(1,A1:A5))', '9', '5'], ['=VSTACK(SUBTOTAL(9,A1:A5),A1:A3)', '21', '6'],
      ['=FILTER(A1:A5,AGGREGATE(3,1,OFFSET(A1,ROW(A1:A5)-1,0)))', '15', '15'], ['=A1:A5*AGGREGATE(9,0,A1:A5)', '225', '225'], ['=FILTER(A1:A5,A1:A5>AGGREGATE(1,3,A1:A5))', '9', '9'], ['=VSTACK(AGGREGATE(9,2,A1:A5),A1:A3)', '21', '21'],
      // (one value found is a list still)
      ['=FILTER(A1:A5,A1:A5>AGGREGATE(1,0,A1:A5)+1)', '5', '5'],
    ]) {
      const o = await open(five)
      await type(o, { C1: list, E1: '=SUM(C1:C6)', E2: '=SUBTOTAL(9,C1:C6)', E3: '=AGGREGATE(9,3,C1:C6)', E4: '=SUBTOTAL(9,C1#)' })
      expect([list, ...(await shown(o, 'E1', 'E2', 'E3', 'E4'))]).toEqual([list, sum, total, total, total])
    }
    // (an array formula of a file, entered over its cells; one of a single cell is a total)
    const file = (f: string, ref: string) => book({ sheets: [{ name: 'S', rows: `<row r="1"><c r="A1"><v>5</v></c><c r="C1"><f t="array" ref="${ref}">${f}</f><v>5</v></c></row><row r="2"><c r="A2"><v>7</v></c>${ref === 'C1' ? '' : '<c r="C2"><v>7</v></c>'}</row>` }] })
    for (const [f, ref, total] of [['SUBTOTAL(9,OFFSET(A1,ROW(A1:A2)-1,0))', 'C1:C2', '7'], ['_xlfn.AGGREGATE(9,2,OFFSET(A1,ROW(A1:A2)-1,0))', 'C1:C2', '12'], ['_xlfn.AGGREGATE(14,6,A1:A2/(A1:A2&gt;5),1)', 'C1', '0']]) {
      const o = await openBook(await file(f, ref))
      await type(o, { E1: '=SUBTOTAL(9,C1:C2)' })
      expect([f, ...(await shown(o, 'E1'))]).toEqual([f, total])
    }
  })
})

test('in a room both copies compute the same, whoever typed the totals', async () => {
  const src = await book({ sheets: [{ name: 'S', rows: rows(column(AGG)) }] })
  const hub = new CollabHub()
  const copies: { client: DocumentClient; collab: Collab }[] = []
  for (const who of ['Ann', 'Bob']) {
    const client = await DocumentClient.open(src, { worker: false })
    copies.push({ client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name: who } }) })
    await client.call('xlsx.load', 0)
  }
  const settle = async () => {
    const all = (f: (c: Collab) => boolean) => copies.every((x) => f(x.collab))
    for (let i = 0; i < 1000; i++) {
      await Bun.sleep(5)
      if (all((c) => c.status === 'live' && c.pending === 0) && copies[0].collab.session.rev === copies[1].collab.session.rev) return Promise.all(copies.map((x) => x.collab.session.idle()))
    }
    throw new Error('did not settle')
  }
  const put = (i: number, ref: string, input: string) => copies[i].client.call('xlsx.set', 0, [{ ...at(ref), input }])
  await settle()
  await put(0, 'C1', '=SUBTOTAL(9,A1:A6)')
  await put(1, 'A6', '=AGGREGATE(9,2,A4:A5)')
  await settle()
  await put(1, 'A1', '11')
  await settle()
  const both = () => Promise.all(copies.map(async (x) => (await x.client.call('xlsx.block', 0, 0, 6)).rows[0].cells.find((c) => c[0] === 2)?.[1]))
  expect(await both()).toEqual(['20', '20'])
  // (the same again changes nothing; a total that the other one makes a number counts from then on)
  await put(1, 'A1', '11')
  await put(1, 'A3', '100')
  await settle()
  expect(await both()).toEqual(['120', '120'])
  for (const { client, collab } of copies) {
    collab.close()
    client.destroy()
  }
})

test('made-up lists: a grand total is what the rows give without the totals among them', async () => {
  let seed = 1236
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  let met = 0
  for (let round = 0; round < 50; round++) {
    const grid: (CellSpec | null)[][] = []
    /** what each cell of column A holds, and whether it is a total */
    const held: { v: number; total: boolean }[] = []
    const later: Record<string, string> = {}
    for (let group = 0; group < 3; group++) {
      const from = grid.length + 1
      for (let k = 0; k < 1 + rnd(4); k++) {
        const v = rnd(100) - 20
        grid.push([v])
        held.push({ v, total: false })
      }
      const ref = `A${from}:A${grid.length}`
      const f = [`SUBTOTAL(9,${ref})`, `AGGREGATE(9,${rnd(8)},${ref})`, `SUM(${ref})`, `IF(TRUE,AGGREGATE(9,6,${ref}),0)`][rnd(4)]
      const sum = held.slice(from - 1).reduce((s, x) => s + x.v, 0)
      const total = !f.startsWith('SUM')
      if (total) met++
      held.push({ v: sum, total })
      if (rnd(2)) grid.push([{ f: f.replace('AGGREGATE', '_xlfn.AGGREGATE') }])
      else {
        grid.push([null])
        later[`A${grid.length}`] = `=${f}`
      }
    }
    const o = await open(grid)
    const all = `A1:A${grid.length}`
    await type(o, { ...later, A1: String(held[0].v), C1: `=SUBTOTAL(9,${all})`, C2: `=AGGREGATE(9,${rnd(4)},${all})`, C3: `=AGGREGATE(9,${4 + rnd(4)},${all})`, C4: `=SUBTOTAL(2,${all})`, C5: `=AGGREGATE(4,3,${all})` })
    const [some, every] = [held.filter((x) => !x.total).map((x) => x.v), held.map((x) => x.v)]
    const sum = (xs: number[]) => String(xs.reduce((s, x) => s + x, 0))
    expect({ round, grid, later, got: await shown(o, 'C1', 'C2', 'C3', 'C4', 'C5') }).toEqual({ round, grid, later, got: [sum(some), sum(some), sum(every), String(some.length), String(Math.max(...some))] })
  }
  expect(met).toBeGreaterThan(60)
})

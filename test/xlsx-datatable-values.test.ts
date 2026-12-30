/** #724: the results of a what-if data table are computed with the sheet: each value at its edge in the place of the input cell. */
import { describe, expect, test } from 'bun:test'
import { strFromU8 } from 'fflate'
import { unzipBlob } from './package-closed'
import { MAX_COL } from '../src/core/xlsx/workbook'
import { book, cell, openBook, type BookSpec, type CellSpec } from './xlsx-builder'

type Book = Awaited<ReturnType<typeof openBook>>
const A = (c: number) => String.fromCharCode(65 + c)
const at = (ref: string) => ({ r: Number(ref.slice(1)) - 1, c: ref.charCodeAt(0) - 65 })
/** the rows of a sheet from its cells by address; a cell given as `<…>` is written as it is */
function sheet(cells: Record<string, CellSpec>): string {
  const rows = new Map<number, string[]>()
  for (const [ref, v] of Object.entries(cells).sort(([a], [b]) => at(a).r - at(b).r || at(a).c - at(b).c)) {
    const { r } = at(ref)
    if (!rows.has(r)) rows.set(r, [])
    rows.get(r)!.push(typeof v === 'string' && v.startsWith('<') ? `<c r="${ref}">${v}</c>` : cell(ref, v))
  }
  return [...rows].map(([r, xml]) => `<row r="${r + 1}">${xml.join('')}</row>`).join('')
}
/** the cells of a data table over `ref`, all holding 0: what the file says is none of what they come to */
function table(ref: string, attrs: string): Record<string, CellSpec> {
  const [a, b] = ref.split(':').map(at)
  const out: Record<string, CellSpec> = {}
  for (let r = a.r; r <= b.r; r++) for (let c = a.c; c <= b.c; c++) out[A(c) + (r + 1)] = r === a.r && c === a.c ? `<f t="dataTable" ref="${ref}" ${attrs}/><v>0</v>` : 0
  return out
}
const open = async (cells: Record<string, CellSpec>, more: Record<string, CellSpec>[] = [], spec: Partial<BookSpec> = {}) =>
  openBook(await book({ sheets: [cells, ...more].map((c, i) => ({ name: ['Loan', 'Model', 'More'][i], rows: sheet(c) })), ...spec }))
const call = (o: Book, method: any, ...args: any[]) => o.engine.call(method, args) as Promise<any>
const set = (o: Book, ref: string, input: string, s = 0) => call(o, 'xlsx.set', s, [{ ...at(ref), input }])
/** what the cells of `ref` show, row by row */
async function show(o: Book, ref: string, s = 0): Promise<string[][]> {
  const [a, b] = ref.split(':').map(at)
  const block = await call(o, 'xlsx.block', s, a.r, b.r + 1)
  const out: string[][] = []
  for (let r = a.r; r <= b.r; r++) {
    const row = block.rows.find((x: any) => x.r === r)
    out.push(Array.from({ length: b.c - a.c + 1 }, (_, i) => String(row?.cells.find((c: any) => c[0] === a.c + i)?.[1] ?? '')))
  }
  return out
}
const xml = async (o: Book) => strFromU8((await unzipBlob((await call(o, 'save')) as Blob))['xl/worksheets/sheet1.xml'])

const LOAN = { B1: 0.1, B2: 1000, B3: { f: 'B1*B2', v: 100 }, B6: { f: 'B3', v: 100 }, A7: 0.12, A8: 0.08, A9: 0.1 } satisfies Record<string, CellSpec>
const DOWN = 'dt2D="0" dtr="0" r1="B1"'

describe('#724 the results of a what-if data table', () => {
  test('one input, its values in a column: computed again when a number its formula reads changes, and undone', async () => {
    const o = await open({ ...LOAN, ...table('B7:B9', DOWN), D7: { f: 'SUM(B7:B9)', v: 0 } })
    const res = await set(o, 'B2', '2000')
    expect(await show(o, 'B7:B9')).toEqual([['240'], ['160'], ['200']])
    expect(res.staleTables).toBeUndefined()
    // what reads its results follows
    expect(await show(o, 'D7:D7')).toEqual([['600']])
    // the input cell itself is not in them
    await set(o, 'B1', '0.5')
    expect(await show(o, 'B7:B9')).toEqual([['240'], ['160'], ['200']])
    await set(o, 'A8', '0.5')
    expect(await show(o, 'B7:B9')).toEqual([['240'], ['1000'], ['200']])
    await call(o, 'xlsx.undo')
    await call(o, 'xlsx.undo')
    await call(o, 'xlsx.undo')
    expect(await show(o, 'B7:B9')).toEqual([['120'], ['80'], ['100']])
    await call(o, 'xlsx.redo')
    expect(await show(o, 'B7:B9')).toEqual([['240'], ['160'], ['200']])
  })

  test('it is saved as a table with its new results, and read again', async () => {
    const o = await open({ ...LOAN, ...table('B7:B9', DOWN) })
    await set(o, 'B2', '2000')
    const out = await xml(o)
    expect(out).toContain('<c r="B7"><f t="dataTable" ref="B7:B9" dt2D="0" dtr="0" r1="B1"/><v>240</v></c>')
    expect(out).toContain('<c r="B8"><v>160</v></c>')
    expect(out).toContain('<c r="B9"><v>200</v></c>')
    const again = await openBook((await call(o, 'save')) as Blob)
    await set(again, 'B2', '3000')
    expect(await show(again, 'B7:B9')).toEqual([['360'], ['240'], ['300']])
    await expect(set(again, 'B8', '5')).rejects.toThrow()
  })

  test('one input, its values in a row, two formulas', async () => {
    const o = await open({ B1: 2, B2: 10, C5: 1, D5: 2, E5: 3, B6: { f: 'B1*B2', v: 20 }, B7: { f: 'B2-B1', v: 8 }, ...table('C6:E7', 'dt2D="0" dtr="1" r1="B1"') })
    await set(o, 'B2', '20')
    expect(await show(o, 'C6:E7')).toEqual([['20', '40', '60'], ['19', '18', '17']])
  })

  test('two inputs: the row above goes into the first, the column into the second', async () => {
    const o = await open({ B1: 5, B2: 7, B3: 1, A5: { f: 'B1*10+B2+B3', v: 58 }, B5: 1, C5: 2, A6: 3, A7: 4, ...table('B6:C7', 'dt2D="1" dtr="1" r1="B1" r2="B2"') })
    await set(o, 'B3', '100')
    expect(await show(o, 'B6:C7')).toEqual([['113', '123'], ['114', '124']])
  })

  test('a change its formula reads only with other inputs, on another sheet, through a name, an array and a long chain', async () => {
    const chain: Record<string, CellSpec> = { A1: { f: 'Loan!B1', v: 0 } }
    for (let r = 2; r <= 400; r++) chain[`A${r}`] = { f: `A${r - 1}+$B$1`, v: 0 }
    chain.B1 = 1
    const o = await open(
      { B1: 0, B2: 7, B6: { f: 'IF(B1>5,B2,0)', v: 0 }, C6: { f: 'Model!A400', v: 0 }, D6: { f: 'SUM(IF(E1:E3>Rate,E1:E3))', v: 0 }, E1: 1, E2: 10, E3: 100, A7: 9, A8: 50, ...table('B7:D8', DOWN) },
      [chain],
      { names: '<definedName name="Rate">Loan!$B$1</definedName>' },
    )
    await set(o, 'B2', '8')
    expect((await show(o, 'B7:B8'))).toEqual([['8'], ['8']])
    await set(o, 'B1', '2', 1)
    expect((await show(o, 'C7:C8'))).toEqual([['807'], ['848']])
    await call(o, 'xlsx.set', 0, [{ ...at('D6'), input: '=SUMPRODUCT((E1:E3>Rate)*E1:E3)' }])
    expect((await show(o, 'D7:D8'))).toEqual([['110'], ['100']])
  })

  test('a table whose formula reads the results of another is computed after it', async () => {
    // (the first table is on B1; the second, further up in the sheet, on E1 and the sum of the first)
    const o = await open({ ...LOAN, ...table('B7:B9', DOWN), E1: 1, E2: { f: 'E1*SUM(B7:B9)', v: 0 }, D3: 1, D4: 2, ...table('E3:E4', 'dt2D="0" dtr="0" r1="E1"') })
    await set(o, 'B2', '2000')
    expect(await show(o, 'E3:E4')).toEqual([['600'], ['1200']])
  })

  test('where the results cannot be known they stay, and that is said', async () => {
    const stays = async (cells: Record<string, CellSpec>, ref = 'B2', input = '2000') => {
      const o = await open(cells)
      const res = await set(o, ref, input)
      expect(await show(o, 'B7:B9')).toEqual([['0'], ['0'], ['0']])
      expect(res.staleTables).toEqual([{ sheet: 0, r: 6, c: 1 }])
      expect(await xml(o)).toContain('<f t="dataTable" ref="B7:B9"')
    }
    // a function there is not here; the table's own results; a value at the edge that follows from the input
    await stays({ ...LOAN, B3: { f: 'NOSUCH(B1)+B2', v: 100 }, ...table('B7:B9', DOWN), B2: 1000, B6: { f: 'B2+NOSUCH(B1)', v: 5 } }, 'A7', '3')
    await stays({ ...LOAN, B3: { f: 'B1*B2+B9', v: 100 }, ...table('B7:B9', DOWN) })
    await stays({ ...LOAN, A8: { f: 'B1/2', v: 0.05 }, ...table('B7:B9', DOWN) })
    // the input cell cut and pasted elsewhere: the formula follows it, the table does not
    const o = await open({ ...LOAN, ...table('B7:B9', DOWN) })
    const clip = await call(o, 'xlsx.copy', 0, { r0: 0, c0: 1, r1: 0, c1: 1 })
    await call(o, 'xlsx.sheetOp', 0, { op: 'paste', range: { r0: 0, c0: 4, r1: 0, c1: 4 }, cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: 0, c0: 1 }, moved: true, clears: true })
    expect((await set(o, 'B2', '2000')).staleTables).toEqual([{ sheet: 0, r: 6, c: 1 }])
    expect(await show(o, 'B3:B9')).toEqual([['200'], [''], [''], ['200'], ['120'], ['80'], ['100']])
  })

  test('random numbers are drawn for each result, and an unrelated edit does not count as a change', async () => {
    const o = await open({ B1: 1, B6: { f: 'RAND()+B1*0', v: 0.5 }, A7: 1, A8: 2, A9: 3, ...table('B7:B9', DOWN) })
    await set(o, 'E1', 'x')
    const drawn = (await show(o, 'B7:B9')).flat()
    expect(new Set(drawn).size).toBe(3)
  })

  test('an empty value at the edge is an empty input, an error one gives its error', async () => {
    const o = await open({ B1: 5, B2: 1, B6: { f: 'B1+B2', v: 6 }, A7: 3, A9: { f: '1/0', v: 0 }, ...table('B7:B9', DOWN) })
    await set(o, 'A9', '=1/0')
    await set(o, 'B2', '10')
    expect(await show(o, 'B7:B9')).toEqual([['13'], ['10'], ['#DIV/0!']])
  })

  test('rows inserted above it, and a duplicated sheet, keep it computed', async () => {
    const o = await open({ ...LOAN, ...table('B7:B9', DOWN) })
    await call(o, 'xlsx.sheetOp', 0, { op: 'insertRows', at: 1, n: 2 })
    await set(o, 'B4', '2000')
    expect(await show(o, 'B9:B11')).toEqual([['240'], ['160'], ['200']])
    await call(o, 'xlsx.undo')
    await call(o, 'xlsx.undo')
    expect(await show(o, 'B7:B9')).toEqual([['120'], ['80'], ['100']])
    await call(o, 'xlsx.bookOp', { op: 'duplicate', index: 0 })
    await set(o, 'B2', '5000', 1)
    expect(await show(o, 'B7:B9', 1)).toEqual([['600'], ['400'], ['500']])
    expect(await show(o, 'B7:B9')).toEqual([['120'], ['80'], ['100']])
  })

  /** a chain of `n` formulas down column H, from B1 (0.1) and with it at each step */
  const chain = (n: number) => Object.fromEntries(Array.from({ length: n }, (_, i) => [`H${i + 1}`, { f: i ? `H${i}+$B$1` : 'B1', v: (i + 1) / 10 }])) as Record<string, CellSpec>
  const values = (from: number, n: number) => Object.fromEntries(Array.from({ length: n }, (_, i) => [`A${from + i}`, i / 100])) as Record<string, CellSpec>

  test('a table that is too much work keeps no other from being computed, before or behind it', async () => {
    const o = await open({ B1: 0.1, B2: 1000, ...chain(3000), B6: { f: 'H3000*B2', v: 300000 }, ...values(7, 100), ...table('B7:B106', DOWN), B200: { f: 'B1*B2', v: 100 }, A201: 0.12, A202: 0.08, ...table('B201:B202', DOWN) })
    const res = await set(o, 'B2', '2000')
    expect(await show(o, 'B201:B202')).toEqual([['240'], ['160']])
    expect(res.staleTables).toEqual([{ sheet: 0, r: 6, c: 1 }])
    expect(await show(o, 'B7:B8')).toEqual([['0'], ['0']])
    await set(o, 'B2', '3000')
    expect(await show(o, 'B201:B202')).toEqual([['360'], ['240']])
    // its model made short: it is computed from then on
    await set(o, 'H2990', '=B1')
    expect((await show(o, 'B7:B8')).map(([v]) => Number(v))).toEqual([0, 330])
  })

  test('all tables of a workbook have a bound together: those it leaves no room for keep their results, the small ones do not', async () => {
    // (each of the first three is just within what one may take)
    const tables = Array.from({ length: 3 }, (_, i) => ({ ...values(i * 200 + 10, 100), [`B${i * 200 + 9}`]: { f: 'H1500*B2', v: 0 }, ...table(`B${i * 200 + 10}:B${i * 200 + 109}`, DOWN) }))
    const o = await open({ B1: 0.1, B2: 1000, ...chain(1500), ...Object.assign({}, ...tables), B700: { f: 'B1*B2', v: 100 }, A701: 0.12, ...table('B701:B701', DOWN) })
    await set(o, 'B2', '2')
    expect(await show(o, 'B11:B11')).toEqual([['30']])
    expect(await show(o, 'B411:B411')).toEqual([['0']])
    expect(await show(o, 'B701:B701')).toEqual([['0.24']])
  })

  test('an input cell past the last one used, read by a whole column', async () => {
    const o = await open({ A3: 1, B6: { f: 'SUM(D:D)+A3', v: 1 }, A7: 1, A8: 2, A9: 3, ...table('B7:B9', 'dt2D="0" dtr="0" r1="D20"') })
    await set(o, 'A3', '10')
    expect(await show(o, 'B7:B9')).toEqual([['11'], ['12'], ['13']])
  })

  /** each leaves the sheet with what it had, and may leave the engine with the size it had meanwhile */
  const put = (o: Book, r: number, c: number, input: string) => call(o, 'xlsx.set', 0, [{ r, c, input }])
  const cleared = (r: number, c: number) => async (o: Book) => { await put(o, r, c, '1'); await put(o, r, c, '') }
  const PAST: Record<string, (o: Book) => Promise<unknown>> = {
    'a cell far down typed and cleared': cleared(1_048_000, 5),
    'a cell far down typed, and undone': async (o) => { await put(o, 1_048_000, 5, '1'); await call(o, 'xlsx.undo') },
    'a cell far to the right typed and cleared': cleared(30, MAX_COL - 1),
    'a cell far to the right typed, and undone': async (o) => { await put(o, 30, MAX_COL - 1, '1'); await call(o, 'xlsx.undo') },
    'rows inserted above, and undone': async (o) => { await call(o, 'xlsx.sheetOp', 0, { op: 'insertRows', at: 3, n: 50_000 }); await call(o, 'xlsx.undo') },
    'a far cell made bold, and a far row high': async (o) => {
      await call(o, 'xlsx.format', 0, { r0: 1_048_000, c0: 5, r1: 1_048_000, c1: 5 }, { bold: true })
      await call(o, 'xlsx.format', 0, { r0: 30, c0: MAX_COL - 1, r1: 30, c1: MAX_COL - 1 }, { bold: true })
      await call(o, 'xlsx.sheetOp', 0, { op: 'rowHeight', r0: 1_048_100, r1: 1_048_100, px: 50 })
    },
  }
  for (const [past, act] of Object.entries(PAST)) {
    test(`${past}: a table is computed as in the file saved and opened`, async () => {
      // (whole columns and rows: as references, and where only computing the formula shows them)
      for (const read of ['SUM(D:D)', 'SUM(3:3)', 'SUM(INDIRECT("D:D"))', 'SUM(INDIRECT("3:3"))']) {
        const o = await open({ B1: 0.1, B2: 1000, C2: 5, B6: { f: `B1*B2+0*${read}+D1`, v: 100 }, ...values(7, 200), ...table('B7:B206', 'dt2D="0" dtr="0" r1="D1"') })
        // (the input cell is in the column, and another one in the row: each result reads them anew)
        await set(o, 'E3', '=D1')
        await act(o)
        const again = await openBook((await call(o, 'save')) as Blob)
        for (const x of [o, again]) await set(x, 'B2', '2000')
        expect([read, await show(again, 'B7:B9')]).toEqual([read, [['200'], ['200.01'], ['200.02']]])
        expect([read, await show(o, 'B7:B206')]).toEqual([read, await show(again, 'B7:B206')])
      }
    }, 20_000)
  }

  test('a far cell that stays makes the table too much work, in a copy that saw it typed and in the file opened; gone, it is computed', async () => {
    const o = await open({ B1: 0.1, B2: 1000, B6: { f: 'B1*B2+0*SUM(D:D)+D1', v: 100 }, ...values(7, 3), ...table('B7:B9', 'dt2D="0" dtr="0" r1="D1"') })
    await set(o, 'B2', '2000')
    expect(await show(o, 'B8:B8')).toEqual([['200.01']])
    await put(o, 1_048_000, 5, '1')
    const again = await openBook((await call(o, 'save')) as Blob)
    for (const x of [o, again]) {
      expect((await set(x, 'B2', '3000')).staleTables).toHaveLength(1)
      expect(await show(x, 'B8:B8')).toEqual([['200.01']])
      await put(x, 1_048_000, 5, '')
      await set(x, 'B2', '4000')
      expect(await show(x, 'B8:B8')).toEqual([['400.01']])
    }
  })

  test('a formula without a reference that becomes one: the weight is found anew', async () => {
    const o = await open({ B1: 0.1, B2: 1000, B4: { f: '1+1', v: 2 }, B6: { f: 'B1*B2+B4', v: 102 }, ...values(7, 100), ...table('B7:B106', DOWN), ...chain(3000) })
    await set(o, 'B2', '2000')
    expect(await show(o, 'B8:B8')).toEqual([['22']])
    // (it may read the whole model now)
    await set(o, 'B4', '=SUM(INDIRECT("H"&1))')
    const again = await openBook((await call(o, 'save')) as Blob)
    for (const x of [o, again]) await set(x, 'B2', '1000')
    expect(await show(o, 'B7:B106')).toEqual(await show(again, 'B7:B106'))
    expect(await show(o, 'B8:B8')).toEqual([['22']])
  })

  test('a table that comes back is of what it reads now', async () => {
    const o = await open({ ...LOAN, ...table('B7:B9', DOWN) })
    await set(o, 'B2', '1000')
    await call(o, 'xlsx.set', 0, [6, 7, 8].map((r) => ({ r, c: 1, input: '' })))
    await call(o, 'xlsx.undo')
    expect(await show(o, 'B7:B9')).toEqual([['120'], ['80'], ['100']])
    expect(await xml(o)).toContain('<f t="dataTable" ref="B7:B9"')
  })

  test('a table over many values with a long model takes no time at each change', async () => {
    const cells: Record<string, CellSpec> = { B1: 1, B2: 1 }
    cells.D1 = { f: 'B1', v: 1 }
    for (let r = 2; r <= 3000; r++) cells[`D${r}`] = { f: `D${r - 1}+$B$2`, v: r }
    cells.B6 = { f: 'D3000', v: 3000 }
    for (let r = 7; r <= 1006; r++) cells[`A${r}`] = r
    const o = await open({ ...cells, ...table('B7:B1006', DOWN) })
    expect((await set(o, 'B2', '2')).staleTables).toEqual([{ sheet: 0, r: 6, c: 1 }])
    // (seen before it is begun, from the formulas: 0.5 s at each change where it was begun and given up)
    const t = performance.now()
    for (let i = 0; i < 10; i++) expect((await set(o, i % 2 ? 'B2' : 'A9', String(i + 3))).staleTables).toHaveLength(1)
    expect(performance.now() - t).toBeLessThan(2000)
  }, 60_000)
})

/** small numbers for the random models, the same in every run */
function numbers(seed: number) {
  let x = seed
  return (n: number) => ((x = (x * 1103515245 + 12345) & 0x7fffffff), (x >> 8) % n)
}

test('#724 random models: the results are what the formula gives with each value typed into the input cells', async () => {
  let computed = 0
  for (let seed = 1; seed <= 90; seed++) {
    const rnd = numbers(seed)
    const pick = <T,>(list: readonly T[]) => list[rnd(list.length)]
    // D1:D12 the model, each row reading the inputs, constants (F1:F6) and rows above; the edge reads some of them
    const operand = (row: number) => (row > 1 && rnd(2) ? `D${1 + rnd(row - 1)}` : pick(['B1', '$B$2', 'B1', '$B$2', 'F1', 'F2', 'F3', String(1 + rnd(9))]))
    const formula = (row: number): string => {
      const [a, b] = [operand(row), operand(row)]
      return pick([`${a}+${b}`, `${a}*2-${b}`, `IF(${a}>${b},${b},${a}+1)`, `SUM(F1:F6)+${a}`, `SUM(D1:D${Math.max(1, row - 1)},${a})`.replace(row === 1 ? 'D1:D1,' : '\0', ''), `IFERROR(${a}/(${b}-3),7)`, `SUMIF(F1:F6,">"&${a})`, `INDEX(F1:F6,1+MOD(INT(ABS(${a})),6))`, `ROUND(${a}/7,2)&""`, `VLOOKUP(${a},F1:G6,2,TRUE)`, `COUNTIF(D1:D${Math.max(1, row - 1)},${b})`.replace(row === 1 ? 'D1:D1' : '\0', 'F1:F6'), `OFFSET(F1,MOD(INT(ABS(${a})),6),0)`, `MAX(${a},${b},F4)`])
    }
    const model: Record<string, CellSpec> = { B1: rnd(9), B2: rnd(9) }
    for (let i = 1; i <= 6; i++) Object.assign(model, { [`F${i}`]: i * 2 - rnd(2), [`G${i}`]: rnd(50) })
    for (let r = 1; r <= 12; r++) model[`D${r}`] = { f: formula(r), v: 0 }
    const both = rnd(2) === 1
    const across = rnd(2) === 1
    const values = [rnd(12), rnd(12), rnd(12)]
    const more = [rnd(12), rnd(12), rnd(12)]
    const cells: Record<string, CellSpec> = { ...model }
    const last = [`D${7 + rnd(6)}`, `D${7 + rnd(6)}`]
    if (both) {
      cells.A20 = { f: last[0], v: 0 }
      values.forEach((v, i) => { cells[`${A(1 + i)}20`] = v; cells[`A${21 + i}`] = more[i] })
      Object.assign(cells, table('B21:D23', 'dt2D="1" dtr="1" r1="B1" r2="B2"'))
    } else if (across) {
      values.forEach((v, i) => { cells[`${A(1 + i)}20`] = v })
      last.forEach((f, i) => { cells[`A${21 + i}`] = { f, v: 0 } })
      Object.assign(cells, table('B21:D22', 'dt2D="0" dtr="1" r1="B2"'))
    } else {
      values.forEach((v, i) => { cells[`A${21 + i}`] = v })
      last.forEach((f, i) => { cells[`${A(1 + i)}20`] = { f, v: 0 } })
      Object.assign(cells, table('B21:C23', 'dt2D="0" dtr="0" r1="B1"'))
    }
    const o = await open(cells)
    const change = `F${1 + rnd(6)}`
    const to = String(1 + rnd(20))
    // (every formula is computed, as the file gives them no value of their own)
    for (let r = 1; r <= 12; r++) await set(o, `D${r}`, `=${(model[`D${r}`] as { f: string }).f}`)
    await set(o, change, to)
    const got = await show(o, both ? 'B21:D23' : across ? 'B21:D22' : 'B21:C23')
    const plain = await open(model)
    for (let r = 1; r <= 12; r++) await set(plain, `D${r}`, `=${(model[`D${r}`] as { f: string }).f}`)
    await set(plain, change, to)
    const want: string[][] = got.map((row) => row.map(() => ''))
    for (let i = 0; i < want.length; i++) for (let j = 0; j < want[i].length; j++) {
      if (both) {
        await set(plain, 'B1', String(values[j]))
        await set(plain, 'B2', String(more[i]))
      } else await set(plain, across ? 'B2' : 'B1', String(values[across ? j : i]))
      await set(plain, 'Z1', `=${last[both ? 0 : across ? i : j]}`)
      want[i][j] = (await show(plain, 'Z1:Z1'))[0][0]
    }
    /** whether a formula of the model follows from `cell` */
    const reads = (f: string, cell: string): boolean => {
      const m = f.replace(/\$/g, '')
      const rows = [...m.matchAll(/D(\d+)(?::D(\d+))?/g)].flatMap(([, x, y]) => Array.from({ length: +(y ?? x) - +x + 1 }, (_, i) => +x + i))
      return m.includes(cell) || rows.some((r) => reads((model[`D${r}`] as { f: string }).f, cell))
    }
    // (an input cell that no formula of the table follows from: it keeps what the file has)
    const asked = both ? last.slice(0, 1) : last
    if ((both ? ['B1', 'B2'] : [across ? 'B2' : 'B1']).every((cell) => asked.some((f) => reads(f, cell)))) {
      computed++
      expect({ seed, got }).toEqual({ seed, got: want })
    } else expect({ seed, got }).toEqual({ seed, got: want.map((row) => row.map(() => '0')) })
  }
  expect(computed).toBeGreaterThan(25)
}, 120_000)

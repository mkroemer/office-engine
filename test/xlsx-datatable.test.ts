/** #724: a what-if data table is one block, and a change of what it reads is said where its results are not computed here. */
import { describe, expect, test } from 'bun:test'
import { strFromU8 } from 'fflate'
import { ARRAY_PART, ARRAY_SORT } from '../src/core/xlsx/types'
import { unzipBlob } from './package-closed'
import { book, openBook } from './xlsx-builder'

/** a rate in B1, a loan in B2, their product in B3 and B6; A7:A9 rates, B7:B9 a one-variable data table on B1 */
const sample = (formula = 'B3') =>
  book({
    sheets: [
      {
        name: 'Loan',
        rows:
          '<row r="1"><c r="B1"><v>0.1</v></c></row><row r="2"><c r="B2"><v>1000</v></c></row><row r="3"><c r="B3"><f>B1*B2</f><v>100</v></c></row>' +
          `<row r="6"><c r="B6"><f>${formula}</f><v>100</v></c></row>` +
          '<row r="7"><c r="A7"><v>0.12</v></c><c r="B7"><f t="dataTable" ref="B7:B9" dt2D="0" dtr="0" r1="B1"/><v>120</v></c></row>' +
          '<row r="8"><c r="A8"><v>0.08</v></c><c r="B8"><v>80</v></c></row><row r="9"><c r="A9"><v>0.1</v></c><c r="B9"><v>100</v></c></row>',
      },
    ],
  })

const open = async (formula?: string) => openBook(await sample(formula))
const call = (o: Awaited<ReturnType<typeof open>>, method: any, ...args: any[]) => o.engine.call(method, args) as Promise<any>
const set = (o: Awaited<ReturnType<typeof open>>, r: number, c: number, input: string) => call(o, 'xlsx.set', 0, [{ r, c, input }])
const sheetXml = async (o: Awaited<ReturnType<typeof open>>) => strFromU8((await unzipBlob((await call(o, 'save')) as Blob))['xl/worksheets/sheet1.xml'])
const TABLE = '<f t="dataTable" ref="B7:B9" dt2D="0" dtr="0" r1="B1"/>'

describe('#724 a what-if data table', () => {
  test('is one block: a part of it is not typed over, cleared, sorted or cut by inserted or deleted rows', async () => {
    const o = await open()
    await expect(set(o, 7, 1, '5')).rejects.toThrow(ARRAY_PART)
    await expect(set(o, 6, 1, '')).rejects.toThrow(ARRAY_PART)
    await expect(call(o, 'xlsx.sheetOp', 0, { op: 'sort', range: { r0: 6, c0: 0, r1: 8, c1: 1 }, by: [{ col: 0, desc: false }] })).rejects.toThrow(ARRAY_SORT)
    await expect(call(o, 'xlsx.sheetOp', 0, { op: 'insertRows', at: 7, n: 1 })).rejects.toThrow(ARRAY_PART)
    await expect(call(o, 'xlsx.sheetOp', 0, { op: 'deleteRows', at: 8, n: 1 })).rejects.toThrow(ARRAY_PART)
    expect(await sheetXml(o)).toContain(TABLE)
    // moved as a whole it is as much of a block where it then is
    await call(o, 'xlsx.sheetOp', 0, { op: 'insertRows', at: 4, n: 2 })
    await expect(set(o, 9, 1, '5')).rejects.toThrow(ARRAY_PART)
    await set(o, 7, 1, '5')
    // and cleared whole it is one no more
    await call(o, 'xlsx.set', 0, [8, 9, 10].map((r) => ({ r, c: 1, input: '' })))
    await set(o, 9, 1, '5')
  })

  test('says when what it reads changed: its inputs, its formula through other cells, its values', async () => {
    // (its formula reads one of its own results: they cannot be computed)
    const o = await open('B3+0*B9')
    const stale = [{ sheet: 0, r: 6, c: 1 }]
    expect((await set(o, 1, 1, '2000')).staleTables).toEqual(stale)
    expect((await set(o, 0, 3, 'elsewhere')).staleTables).toBeUndefined()
    // back to what the file's results belong to: nothing to say
    expect((await set(o, 1, 1, '1000')).staleTables).toBeUndefined()
    expect((await set(o, 6, 0, '0.5')).staleTables).toEqual(stale)
    expect((await call(o, 'xlsx.undo')).staleTables).toBeUndefined()
    expect((await call(o, 'xlsx.redo')).staleTables).toEqual(stale)
    // after rows move the table, it is found where it is
    await call(o, 'xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 })
    expect((await set(o, 2, 1, '3000')).staleTables).toEqual([{ sheet: 0, r: 7, c: 1 }])
  })

  test('with the row of its input cell deleted it stays one block, says its results are stale, and is one when read again', async () => {
    const o = await open()
    const res = await call(o, 'xlsx.sheetOp', 0, { op: 'deleteRows', at: 0, n: 1 })
    expect(res.staleTables).toEqual([{ sheet: 0, r: 5, c: 1 }])
    await expect(set(o, 6, 1, '5')).rejects.toThrow(ARRAY_PART)
    const saved = (await call(o, 'save')) as Blob
    expect(strFromU8((await unzipBlob(saved))['xl/worksheets/sheet1.xml'])).toContain('<f t="dataTable" ref="B6:B8" dt2D="0" dtr="0" del1="1" r1="B1"/>')
    const again = await openBook(saved)
    await expect(set(again, 6, 1, '5')).rejects.toThrow(ARRAY_PART)
    expect(await sheetXml(again)).toContain('del1="1"')
  })
})

/** #444: a sheet that shows its formulas in place of their values (Ctrl+` in Excel, `sheetView showFormulas`) */
import { describe, expect, test } from 'bun:test'
import type { BlockOut } from '../src/core/xlsx/types'
import { book, openBook, rows } from './xlsx-builder'

const sheet = (view = '') => ({
  name: 'S',
  head: `<sheetViews><sheetView workbookViewId="0"${view}/></sheetViews>`,
  rows: rows([
    [1234.5, { f: 'A1*2', v: 2469 }, 'word', true, { f: 'A1+1', v: 1235.5, shared: { si: 0, ref: 'E1:E2' } }],
    [0.30000000000000004, { f: 'B1&"x"', v: '2469x' }, null, null, { f: '', v: 1.3, shared: { si: 0 } }],
  ]),
})

type Engine = Awaited<ReturnType<typeof openBook>>['engine']
const texts = async (engine: Engine, formulas: boolean) => {
  const block = (await engine.call('xlsx.block', [0, 0, 2, false, undefined, formulas])) as BlockOut
  // (as the sheet draws them; `cells` stay the values)
  return block.rows.map((r) => (r.drawn ?? r.cells).map((c) => c[1]))
}
const printed = async (engine: Engine, showFormulas?: boolean) => {
  const out = (await engine.call('pages.svg', [{ sheets: [0], ...(showFormulas === undefined ? {} : { showFormulas }) }])) as { pages: { svg: string }[] }
  return out.pages.map((p) => p.svg).join('')
}

describe('show formulas (#444)', () => {
  test('a cell shows its formula as it is typed, a shared one too; other values without their format', async () => {
    const o = await openBook(await book({ sheets: [sheet()] }))
    await o.engine.call('xlsx.format', [0, { r0: 0, c0: 0, r1: 0, c1: 1 }, { numFmt: '"$"#,##0.00' }])
    expect((await texts(o.engine, false))[0].slice(0, 2)).toEqual(['$1,234.50', '$2,469.00'])
    expect(await texts(o.engine, true)).toEqual([
      ['1234.5', '=A1*2', 'word', 'TRUE', '=A1+1'],
      ['0.3', '=B1&"x"', '=A2+1'],
    ])
    // (nothing of it is in the cells)
    expect((await texts(o.engine, false))[0].slice(0, 2)).toEqual(['$1,234.50', '$2,469.00'])
  })

  test('printed as the file says the sheet is shown, or as asked; the file keeps what it said after an edit', async () => {
    const plain = await openBook(await book({ sheets: [sheet()] }))
    const shown = await openBook(await book({ sheets: [sheet(' showFormulas="1"')] }))
    const said = (svg: string) => svg.includes('A1*2')
    expect(said(await printed(plain.engine))).toBe(false)
    expect(said(await printed(plain.engine, true))).toBe(true)
    expect(said(await printed(shown.engine))).toBe(true)
    expect(said(await printed(shown.engine, false))).toBe(false)
    await shown.set(0, 'C1', 'typed')
    const saved = await (await shown.save()).text('xl/worksheets/sheet1.xml')
    expect(saved).toContain('showFormulas="1"')
  })
  test('the values are told the same whether formulas are shown or not: only the drawing differs', async () => {
    const o = await openBook(await book({ sheets: [sheet()] }))
    await o.engine.call('xlsx.format', [0, { r0: 0, c0: 0, r1: 0, c1: 1 }, { numFmt: 'dd/mm/yyyy' }])
    const read = async (formulas: boolean) => ((await o.engine.call('xlsx.block', [0, 0, 2, true, undefined, formulas])) as BlockOut).rows
    const [values, shown] = [await read(false), await read(true)]
    expect(shown.map((r) => r.cells)).toEqual(values.map((r) => r.cells))
    expect(shown.map((r) => r.drawn?.map((c) => c[1]))[0]).toContain('=A1*2')
    expect(values.every((r) => !r.drawn)).toBe(true)
  })

  test('an array formula is in braces in each of its cells; the formula of a hidden cell stays out', async () => {
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf applyProtection="1"><protection hidden="1"/></xf></cellXfs></styleSheet>`
    const data =
      '<row r="1"><c r="A1"><f t="array" ref="A1:A2">B1:B2*2</f><v>2</v></c><c r="B1"><v>1</v></c><c r="C1" s="1"><f>B1+B2</f><v>3</v></c></row>' +
      '<row r="2"><c r="A2"><v>4</v></c><c r="B2"><v>2</v></c></row>'
    const o = await openBook(await book({ styles, sheets: [{ name: 'S', rows: data, tail: '<sheetProtection sheet="1"/>' }] }))
    expect(await texts(o.engine, true)).toEqual([
      ['{=B1:B2*2}', '1', '3'],
      ['{=B1:B2*2}', '2'],
    ])
  })
})

describe('show formulas, paper (#444)', () => {
  test('a sheet that hides zeros prints its formulas whose value is 0', async () => {
    const data = rows([[0, { f: 'A1*0', v: 0 }]])
    const o = await openBook(await book({ sheets: [{ name: 'S', head: '<sheetViews><sheetView workbookViewId="0" showZeros="0"/></sheetViews>', rows: data }] }))
    expect(await printed(o.engine, true)).toContain('A1*0')
    const block = (await o.engine.call('xlsx.block', [0, 0, 1, true, undefined, true])) as BlockOut
    expect(block.rows[0].drawn?.map((c) => c[1])).toEqual(['0', '=A1*0'])
  })
})

import { describe, expect, test } from 'bun:test'
import { evaluateFormula } from '../src/core/xlsx/formula'
import { formatText, formatValue } from '../src/core/xlsx/numfmt'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

const f = (v: number, fmt: string) => formatValue(v, fmt).text
const text = (formula: string) => evaluateFormula(formula, { provider: { value: () => null, bounds: () => ({ rows: 0, cols: 0 }), hasSheet: () => true }, r: 0, c: 0 })
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;')
/** format `i` of `codes` is the style `i + 1` */
const styles = (...codes: string[]) =>
  `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="${codes.length}">${codes.map((c, i) => `<numFmt numFmtId="${170 + i}" formatCode="${esc(c)}"/>`).join('')}</numFmts>` +
  `<cellXfs count="${codes.length + 1}"><xf numFmtId="0"/>${codes.map((_, i) => `<xf numFmtId="${170 + i}" applyNumberFormat="1"/>`).join('')}</cellXfs></styleSheet>`

// https://github.com/p10node/office-engine/issues/1300
describe('a section of a number format that is an empty text ("") shows nothing', () => {
  test('for zero, for negative numbers, for both, in a color, under a condition', () => {
    expect([1250, -40, 0].map((v) => f(v, '#,##0;-#,##0;""'))).toEqual(['1,250', '-40', ''])
    expect([1250, -40, 0].map((v) => f(v, '0.00;-0.00;"";@'))).toEqual(['1250.00', '-40.00', ''])
    expect([12.5, -40, 0].map((v) => f(v, '0.0%;"";0.0%'))).toEqual(['1250.0%', '', '0.0%'])
    expect([1250, -40, 0].map((v) => f(v, '0;"";""'))).toEqual(['1250', '', ''])
    expect(formatValue(0, '#,##0;[Red]-#,##0;[Blue]""')).toEqual({ text: '', color: '#0000ff' })
    expect([5, 0, -5].map((v) => f(v, '[=0]"";General'))).toEqual(['5', '', '-5'])
    expect([5, 0].map((v) => f(v, '"";"";0'))).toEqual(['', '0'])
    expect([f(45000, 'yyyy-mm-dd;"";""'), f(0, 'yyyy-mm-dd;"";""')]).toEqual(['2023-03-15', ''])
    expect([5, 0].map((v) => f(v, '""'))).toEqual(['', ''])
    expect(text('TEXT(0,"0;-0;""""")')).toBe('')
    expect(text('TEXT(-40,"0.0%;"""";0.0%")')).toBe('')
    expect(text('"["&TEXT(0,"0;-0;""""")&"]"')).toBe('[]')
  })
  test('what stands beside the empty text is shown; a section without one is as it was', () => {
    expect([f(0, '0;-0;""" "'), f(0, '0;-0;"""-"'), f(0, '0;-0;""0'), f(-3, '0;""0'), f(-3, '0;""General')]).toEqual([' ', '-', '0', '3', '3'])
    expect([f(0, '0;-0;'), f(0, '0;-0;" "'), f(0, '0;-0;"-"'), f(7, '0;-0;""')]).toEqual(['', ' ', '-', '7'])
    // (nothing in quotes: the number, as it was)
    expect([f(5, '[Red]'), f(-1, '0;b')]).toEqual(['5', '-1'])
    // the section for text is another one
    expect([formatText('n/a', '0;-0;"";@'), formatText('n/a', '0;-0;""')]).toEqual(['n/a', 'n/a'])
  })
  test('in a workbook: the cell is empty, its value stays, and CSV, the filter and the saved file go by it', async () => {
    const zero = '#,##0;-#,##0;""'
    const o = await openBook(await book({ styles: styles(zero), sheets: [{ name: 'S', rows: rows([['Sold'], ...[1250, 0, -40, 0].map((v): CellSpec[] => [{ s: 1, v }])]), tail: '<autoFilter ref="A1:A5"/>' }] }))
    expect(await Promise.all([1, 2, 3, 4].map((r) => o.shown(0, r, 0)))).toEqual(['1,250', '', '-40', ''])
    expect(((await o.engine.call('xlsx.cell', [0, 2, 0])) as { value: string }).value).toBe('0')
    expect(((await o.engine.call('xlsx.stats', [0, { r0: 1, c0: 0, r1: 4, c1: 0 }])) as { numericCount: number }).numericCount).toBe(4)
    expect(await ((await o.engine.call('xlsx.text', [0, 'csv'])) as Blob).text()).toContain('Sold\r\n"1,250"\r\n\r\n-40\r\n')
    expect(((await o.engine.call('xlsx.filterValues', [0, 0])) as { values: string[] }).values).toEqual(['-40', '1,250', ''])
    await o.set(0, 'A2', '0')
    await o.set(0, 'A3', '3')
    expect([await o.shown(0, 1, 0), await o.shown(0, 2, 0)]).toEqual(['', '3'])
    const xml = await o.save()
    expect(await xml.text('xl/styles.xml')).toContain(esc(zero))
    expect(await xml.text('xl/worksheets/sheet1.xml')).toMatch(/<c r="A5" s="\d+"[^>]*><v>0<\/v>/)
  })
  test('a list held by cells still offers and takes a number that its format hides', async () => {
    const tail = '<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="C1"><formula1>$A$1:$A$3</formula1></dataValidation></dataValidations>'
    for (const code of ['0;-0;""', '0;-0;', ';;;']) {
      const o = await openBook(await book({ styles: styles(code), sheets: [{ name: 'S', rows: rows([0, 5, 10].map((v): CellSpec[] => [{ s: 1, v }])), tail }] }))
      expect([code, await o.engine.call('xlsx.listValues', [0, 0, 2])]).toEqual([code, { values: ['0', '5', '10'], inputs: ['0', '5', '10'] }])
      await o.engine.call('xlsx.set', [0, [{ r: 0, c: 2, input: '0' }], { validate: true }])
      expect(await o.shown(0, 0, 2)).toBe('0')
      await expect(o.engine.call('xlsx.set', [0, [{ r: 0, c: 2, input: '7' }], { validate: true }])).rejects.toThrow()
    }
  })
  test('a hidden number is offered with the signs of the reader, as the numbers beside it are', async () => {
    const tail = '<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="C1"><formula1>$A$1:$A$3</formula1></dataValidation></dataValidations>'
    for (const code of ['0.0;"";0', ';;;', '0.0;-0.0;""']) {
      const o = await openBook(await book({ styles: styles(code), sheets: [{ name: 'S', rows: rows([1.5, 0, -2.5].map((v): CellSpec[] => [{ s: 1, v }])), tail }] }))
      expect([code, await o.engine.call('xlsx.listValues', [0, 0, 2, { decimal: ',', group: '.' }])]).toEqual([code, { values: ['1,5', '0', '-2,5'], inputs: ['1.5', '0', '-2.5'] }])
    }
  })
})

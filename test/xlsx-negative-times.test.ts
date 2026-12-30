import { describe, expect, test } from 'bun:test'
import { evaluateFormula, FormulaError } from '../src/core/xlsx/formula'
import { elapsedFormat, formatValue } from '../src/core/xlsx/numfmt'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

const f = (v: number, fmt: string, date1904 = true) => formatValue(v, fmt, date1904).text
const text = (formula: string, date1904: boolean) => evaluateFormula(formula, { provider: { value: () => null, bounds: () => ({ rows: 0, cols: 0 }), hasSheet: () => true, date1904 }, r: 0, c: 0 })

// https://github.com/p10node/office-engine/issues/1291
describe('negative times and dates', () => {
  test('counted from 1904: the time without its sign, and a minus before it (values of Excel)', () => {
    const excel: [string, number, string][] = [
      ['h:mm', -0.03125, '-0:45'], ['h:mm', -0.5, '-12:00'], ['[h]:mm', -0.5, '-12:00'], ['[h]:mm:ss', -1.5, '-36:00:00'], ['[mm]:ss', -0.5, '-720:00'],
      ['hh:mm:ss', -0.25, '-06:00:00'], ['h:mm AM/PM', -0.25, '-6:00 AM'], ['ss.000', -1.5, '-00.000'], ['dd/mm/yyyy', -2, '-03/01/1904'],
      ['yyyy-mm-dd hh:mm:ss', -1.75, '-1904-01-02 18:00:00'], ['yyyy-mm-dd hh:mm:ss', -0.999999999, '-1904-01-02 00:00:00'], ['dddd yyyy-mm-dd', -2, '-Sunday 1904-01-03'], ['"x"yyyy-mm-dd', -2, '-x1904-01-03'],
      // the section for negative numbers writes the sign itself
      ['yyyy-mm-dd;yyyy-mm-dd', -2, '1904-01-03'], ['yyyy-mm-dd;"neg "yyyy-mm-dd', -2, 'neg 1904-01-03'],
      ['yyyy-mm-dd', -2957003, '-9999-12-31'], ['yyyy-mm-dd', -2957004, '########'],
    ]
    for (const [fmt, v, want] of excel) expect([fmt, v, f(v, fmt)]).toEqual([fmt, v, want])
    expect(formatValue(-0.5, 'h:mm;[Red]-h:mm', true)).toEqual({ text: '-12:00', color: '#ff0000' })
    // times that are not negative, as they were
    expect([f(0, 'h:mm'), f(0.03125, 'h:mm'), f(1.5, '[h]:mm'), f(1, 'dd/mm/yyyy')]).toEqual(['0:00', '0:45', '36:00', '02/01/1904'])
  })
  test('counted from 1900 there are none', () => {
    for (const fmt of ['h:mm', '[h]:mm', 'h:mm AM/PM', 'dd/mm/yyyy', 'h:mm;-h:mm', 'h:mm;@']) expect([fmt, f(-0.5, fmt, false)]).toEqual([fmt, '########'])
  })
  test('`h:mm;@`, as Excel writes its time formats: the last section is for text, not for negative times', () => {
    expect([f(-0.5, 'h:mm;@'), f(-0.5, 'h:mm;-h:mm;@'), f(0, 'h:mm;-h:mm;@'), f(0.5, 'h:mm;@')]).toEqual(['-12:00', '-12:00', '0:00', '12:00'])
  })
  test('TEXT()', () => {
    expect(text('TEXT(-0.5,"h:mm")', true)).toBe('-12:00')
    expect(text('TEXT(-0.5,"h:mm")', false)).toEqual(new FormulaError('#VALUE!'))
    // (no sign before what shows as zero, as for numbers)
    expect([text('TEXT(-0.000001,"h:mm")', true), f(-0.000001, 'h:mm')]).toEqual(['0:00', '-0:00'])
  })
  test('a negative sum counts its hours on, in the section for negative times', () => {
    const at = (fmt: string, v: number) => [elapsedFormat(fmt, v), f(v, elapsedFormat(fmt, v))]
    expect(at('h:mm', -1.5)).toEqual(['[h]:mm', '-36:00'])
    expect(at('h:mm;[Red]-h:mm', -1.5)).toEqual(['h:mm;[Red]-[h]:mm', '-36:00'])
    expect(at('h:mm;@', -1.5)).toEqual(['[h]:mm;@', '-36:00'])
    expect(at('h:mm;;@', -1.5)).toEqual(['h:mm;;@', ''])
    expect(at('h:mm', -0.5)[0]).toBe('h:mm')
  })
  test('in a time sheet: cells, a difference typed, the figures of the selection, CSV and Find', async () => {
    const styles =
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="20" applyNumberFormat="1"/></cellXfs></styleSheet>'
    const t = (v: number): CellSpec => ({ s: 1, v })
    const day = (worked: number, planned: number, r: number): CellSpec[] => [t(worked), t(planned), { s: 1, f: `A${r}-B${r}`, v: worked - planned }]
    const open = async (date1904: string) => openBook(await book({ styles, pr: `date1904="${date1904}"`, sheets: [{ name: 'S', rows: rows([day(0.25, 0.28125, 1), day(0.5, 0.25, 2), day(0.25, 1.75, 3)]) }] }))
    const o = await open('1')
    expect(await Promise.all([0, 1, 2].map((r) => o.shown(0, r, 2)))).toEqual(['-0:45', '6:00', '-12:00'])
    expect(await o.engine.call('xlsx.stats', [0, { r0: 0, c0: 2, r1: 2, c1: 2 }])).toMatchObject({ sumText: '-30:45', averageText: '-10:15' })
    expect(await ((await o.engine.call('xlsx.text', [0, 'csv'])) as Blob).text()).toContain('6:00,6:45,-0:45')
    expect(await o.engine.call('xlsx.find', [0, '-0:45', {}])).toEqual([{ r: 0, c: 2, text: '-0:45' }])
    await o.set(0, 'B1', '0.3125')
    expect(await o.shown(0, 0, 2)).toBe('-1:30')
    const old = await open('0')
    expect(await Promise.all([0, 1, 2].map((r) => old.shown(0, r, 2)))).toEqual(['########', '6:00', '########'])
  })
})

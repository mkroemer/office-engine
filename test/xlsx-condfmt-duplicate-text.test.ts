/** Duplicate and Unique Values (#1293): a number and a text that reads as that number are the same value, as COUNTIF counts them. */
import { describe, expect, test } from 'bun:test'
import type { BlockOut } from '../src/core/xlsx/types'
import { book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const STYLES =
  `<styleSheet xmlns="${NS}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>` +
  '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>'
const rule = (type: string, formula = '') => `<cfRule type="${type}" priority="1" dxfId="0">${formula && `<formula>${formula.replace(/>/g, '&gt;')}</formula>`}</cfRule>`

async function open(values: (CellSpec | null)[], r: string, pr?: string): Promise<Opened> {
  // (`~2024-01-15`: a cell that holds a date as ISO text)
  const xml = rows(values.map((v) => [v])).replace(/ t="inlineStr"><is><t>~([^<]*)<\/t><\/is>/g, ' t="d"><v>$1</v>')
  return openBook(await book({ styles: STYLES, pr, sheets: [{ name: 'S', rows: xml, tail: `<conditionalFormatting sqref="A1:A${values.length}">${r}</conditionalFormatting>` }] }))
}
/** the rows (from 1) whose cell in column A has the fill of the rule */
async function hit(o: Opened, n = 40): Promise<number[]> {
  const b = (await o.engine.call('xlsx.block', [0, 0, n, true])) as BlockOut
  return b.rows.filter((r) => (r.cf ?? []).some(([c0, c1, look]) => c0 <= 0 && c1 >= 0 && look.css?.background)).map((r) => r.r + 1)
}
const twice = async (values: (CellSpec | null)[], pr?: string) => hit(await open(values, rule('duplicateValues'), pr))
const once = async (values: (CellSpec | null)[]) => hit(await open(values, rule('uniqueValues')))

describe('a number in one cell and a text in another', () => {
  test('are duplicates, and not unique', async () => {
    const codes = [10234, 10388, '10234', 10712, '10388', 10901, 'KT-1', 'kt-1']
    expect(await twice(codes)).toEqual([1, 2, 3, 5, 7, 8])
    expect(await once(codes)).toEqual([4, 6])
  })

  test('however the text writes the number', async () => {
    for (const [n, texts] of [
      [1, ['001', '1.0', ' 1 ', '+1', '1E0', '100%']],
      [1234.5, ['1,234.50', '$1,234.5', '1234.5']],
      [-5, ['-5', '(5)', '-005']],
      [0, ['0', '-0', '00', '0.00']],
      [1.23456789012345e-12, ['1.23456789012345E-12']],
      [45306, ['2024-01-15', '15-Jan-2024', 'Jan 15, 2024']],
    ] as [number, string[]][])
      for (const text of texts) expect([text, await twice([n, text])]).toEqual([text, [1, 2]])
    // two texts too
    expect(await twice(['001', '1.0'])).toEqual([1, 2])
  })

  test('are not, where the text is no number, or may be another one', async () => {
    for (const [a, b] of [
      [0, ''], [0, ' '], [1, 'one'], [1, '1 kg'], [1, true], [true, 'TRUE'], [1, '1-1'], [12, '1/2'], [1e300, '1E400'], ['0E12', '0E99'], [0, '1E-400'],
      // (more digits than a number holds: the last ones would not count)
      ['4111111111111111', '4111111111111112'], [4111111111111110, '4111111111111111'], ['100000000000000001', '100000000000000002'],
      // (12 May or 5 December)
      [46154, '5/12/2026'], ['05/12/2026', '5/12/2026'],
    ] as [CellSpec, CellSpec][])
      expect([a, b, await twice([a, b])]).toEqual([a, b, []])
    // the same text twice stays the same
    for (const text of ['4111111111111111', '5/12/2026', '1 kg']) expect([text, await twice([text, 3, text])]).toEqual([text, [1, 3]])
  })

  test('a date as a text is the day it is in a workbook that counts from 1904', async () => {
    expect(await twice(['~2024-01-15', '2024-01-15', 45306], 'date1904="1"')).toEqual([1, 2])
    expect(await twice(['~2024-01-15', '2024-01-15', 45306])).toEqual([1, 2, 3])
  })

  test('follow what is typed', async () => {
    const o = await open([10234, 'x'], rule('duplicateValues'))
    expect(await hit(o)).toEqual([])
    await o.set(0, 'A2', "'010234")
    expect(await hit(o)).toEqual([1, 2])
    await o.engine.call('xlsx.undo', [])
    expect(await hit(o)).toEqual([])
  })
})

test('Duplicate Values are the cells COUNTIF counts more than once, Unique Values those it counts once', async () => {
  let seed = 1293
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  let met = 0
  for (let round = 0; round < 60; round++) {
    const values = Array.from({ length: 14 }, (): CellSpec | null => {
      const n = [0, 1, 5, 1234.5, 45306][rnd(5)]
      const written = { 0: ['0', '0.0'], 1: ['001', '1.0', '100%'], 5: ['5', '05', '5E0'], 1234.5: ['1,234.5', '1234.50'], 45306: ['2024-01-15', '45306'] }[n]!
      return [n, n, written[rnd(written.length)], written[rnd(written.length)], ['kt', 'KT', '1 kg', 'x5'][rnd(4)], null][rnd(6)]
    })
    if (values.some((v) => typeof v === 'string' && /^\d/.test(v))) met++
    const ask = (sign: string) => rule('expression', `COUNTIF($A$1:$A$14,A1)${sign}`)
    const got = { twice: await twice(values), once: await once(values) }
    // (an empty cell is a condition of 0 for COUNTIF)
    const held = (l: number[]) => l.filter((r) => values[r - 1] !== null)
    expect({ values, ...got }).toEqual({ values, twice: held(await hit(await open(values, ask('>1')))), once: held(await hit(await open(values, ask('=1')))) })
  }
  expect(met).toBeGreaterThan(50)
})

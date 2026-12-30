/**
 * Dates, times and the other forms Excel reads in what is typed into a cell (#199), in the order of the viewer's
 * locale (#200). The expected serials are Excel's: 45659 is 2 January 2025.
 */
import { describe, expect, test } from 'bun:test'
import { CollabHub } from '../src/collab/hub'
import { compact, startCollab, type Collab } from '../src/collab'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { dateEditText, dateSyntax, readDateTime, syntaxes } from '../src/core/xlsx/typed-date'
import { at, book, openBook, rows, unzip, type Opened } from './xlsx-builder'

const YEAR = 2026
/** 1 January of the year a date typed without one takes here */
const NEW_YEAR = 46023
const half = 0.5

type Read = [input: string, type: string, value: number | string, format?: string]

const blank = async () => openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]) }] }))
const detail = async (o: Opened, r: number, c = 0) => (await o.engine.call('xlsx.cell', [0, r, c])) as { type: string; value: string; formula?: string; quoted?: boolean }
const formatOf = async (o: Opened, r: number, c = 0) => {
  const wb = (o.engine as any).xlsx
  const d = wb.sheetsData.get(0)!
  const row = d.rows[r] as number[] | undefined
  for (let k = 0; row && k < row.length; k += 4) if (row[k] === c) return wb.styles.xfs[row[k + 3]].numFmt
  return undefined
}

/** what each input gives, typed into its own empty cell */
async function read(inputs: Read[], locale?: string, year: number | undefined = YEAR) {
  const o = await blank()
  await o.engine.call('xlsx.set', [0, inputs.map((x, i) => ({ r: i + 1, c: 0, input: x[0] })), { ...(locale ? { locale } : {}), year }])
  const got: Read[] = []
  for (let i = 0; i < inputs.length; i++) {
    const d = await detail(o, i + 1)
    const fmt = await formatOf(o, i + 1)
    got.push([inputs[i][0], d.formula ? 'formula' : d.type, d.formula ?? (d.type === 'number' ? Number(Number(d.value).toFixed(6)) : d.value), ...(fmt && fmt !== 'General' ? [fmt] : [])] as Read)
  }
  return got
}
const check = async (inputs: Read[], locale?: string) =>
  expect(await read(inputs, locale)).toEqual(inputs.map((x) => (typeof x[2] === 'number' ? [x[0], x[1], Number(x[2].toFixed(6)), ...x.slice(3)] : x)) as Read[])

const time = (h: number, m: number, s = 0) => (h * 3600 + m * 60 + s) / 86400

describe('typed into a cell, as Excel reads it', () => {
  test('en-US: the rows of the issues', () =>
    check(
      [
        ["'0123", 'string', '0123'],
        ['12:30', 'number', time(12, 30), 'h:mm'],
        ['13:45:10', 'number', time(13, 45, 10), 'h:mm:ss'],
        ['1:30 PM', 'number', time(13, 30), 'h:mm AM/PM'],
        ['12:00 am', 'number', 0, 'h:mm AM/PM'],
        ['1/2', 'number', NEW_YEAR + 1, 'd-mmm'],
        ['12/31', 'number', NEW_YEAR + 364, 'd-mmm'],
        ['Jan 5', 'number', NEW_YEAR + 4, 'd-mmm'],
        ['Mar-25', 'number', NEW_YEAR + 83, 'd-mmm'],
        ['5 May', 'number', NEW_YEAR + 124, 'd-mmm'],
        ['1-Jan-2025', 'number', 45658, 'd-mmm-yy'],
        ['January 5, 2025', 'number', 45662, 'd-mmm-yy'],
        ['2025/01/02', 'number', 45659, 'yyyy/mm/dd'],
        ['2025-01-02', 'number', 45659, 'yyyy-mm-dd'],
        ['1/2/2025', 'number', 45659, 'm/d/yyyy'],
        ['2/13/2025', 'number', 45701, 'm/d/yyyy'],
        ['13/2/2025', 'number', 45701, 'm/d/yyyy'],
        ['1/2/29', 'number', 47120, 'm/d/yyyy'],
        ['1/2/30', 'number', 10960, 'm/d/yyyy'],
        ['1/2/2025 1:30 PM', 'number', 45659 + time(13, 30), 'm/d/yyyy h:mm AM/PM'],
        ['(100)', 'number', -100],
        ['($5)', 'number', -5, '"$"#,##0'],
        ['0 1/2', 'number', half, '# ?/?'],
        ['1 1/2', 'number', 1.5, '# ?/?'],
        ['5 %', 'number', 0.05, '0%'],
        ['-5 %', 'number', -0.05, '0%'],
        ['+1+1', 'formula', '=+1+1'],
        ['-5+3', 'formula', '=-5+3'],
      ],
      'en-US',
    ))

  test('en-US: what only looks alike stays as it was', () =>
    check(
      ['3-4', '1.2.3', '12:60', '1:5', '1:30PM', '13:00 PM', '13/2', '2/30', '2/29', '1/2/1899', '1-2-2025', '2025.1.2', 'May', 'March 2024', 'March 2024 report', 'Mar-32', 'Foo 5', '1 / 2', '1/0 cup', '1 1/0', '(-5)', '(a)', '- item', '+84 912 345 678', '-1/2', '+2*3', '(555) 123-4567', '555-1234'].map((s): Read => [s, 'string', s]),
      'en-US',
    ))

  test('en-GB: the day comes first', () =>
    check(
      [
        ['1/2', 'number', NEW_YEAR + 31, 'd-mmm'],
        ['1/2/2025', 'number', 45689, 'dd/mm/yyyy'],
        ['2/13/2025', 'number', 45701, 'dd/mm/yyyy'],
        ['5 Sept 2025', 'number', 45905, 'd-mmm-yy'],
        ['12/31', 'string', '12/31'],
      ],
      'en-GB',
    ))

  test('de-DE: dots, German month names, the day first', () =>
    check(
      [
        ['2.1.2025', 'number', 45659, 'dd.mm.yyyy'],
        ['1/2/2025', 'number', 45689, 'dd.mm.yyyy'],
        ['02.01.25', 'number', 45659, 'dd.mm.yyyy'],
        ['5. März 2025', 'number', 45721, 'd-mmm-yy'],
        ['5 Mär', 'number', NEW_YEAR + 63, 'd-mmm'],
        ['1. Dez.', 'number', NEW_YEAR + 334, 'd-mmm'],
        ['2.1.2025 13:45', 'number', 45659 + time(13, 45), 'dd.mm.yyyy h:mm'],
        ['1.234', 'number', 1234, '#,##0'],
        ['1.2', 'string', '1.2'],
        ['1.2.3', 'string', '1.2.3'],
        ['5 March', 'string', '5 March'],
        ['Mai', 'string', 'Mai'],
        ['+1.000+1', 'string', '+1.000+1'],
      ],
      'de-DE',
    ))

  test('zh-CN: year first, 年月日', () =>
    check(
      [
        ['2025年1月2日', 'number', 45659, 'yyyy"年"m"月"d"日"'],
        ['1月2日', 'number', NEW_YEAR + 1, 'm"月"d"日"'],
        ['2025/1/2', 'number', 45659, 'yyyy/mm/dd'],
        ['1/2/2025', 'number', 45659, 'yyyy/m/d'],
        ['1月', 'string', '1月'],
      ],
      'zh-CN',
    ))

  test('without a locale: the day first, as dates were always read', () =>
    check([
      ['1/2/2025', 'number', 45689, 'dd/mm/yyyy'],
      ['1/15/2025', 'number', 45672, 'mm/dd/yyyy'],
      ['1/2', 'number', NEW_YEAR + 31, 'd-mmm'],
      ['12/31', 'number', NEW_YEAR + 364, 'd-mmm'],
      ['12:30', 'number', time(12, 30), 'h:mm'],
    ]))

  test('year 0, what was not typed now: read as before, whatever the locale', async () => {
    const text = ["'0123", '12:30', '1/2', 'Jan 5', '1-Jan-2025', '(100)', '0 1/2', '5 %', '+1+1', '2025/01/02', '2.1.2025', '1/2/25', '1/2/2025 1:30 PM']
    const inputs: Read[] = [...text.map((s): Read => [s, 'string', s]), ['1/2/2025', 'number', 45689, 'dd/mm/yyyy'], ['2025-01-02 13:45', 'number', 45659 + time(13, 45), 'yyyy-mm-dd hh:mm']]
    expect(await read(inputs, 'en-US', 0)).toEqual(inputs.map((x) => (typeof x[2] === 'number' ? [x[0], x[1], Number(x[2].toFixed(6)), x[3]] : x)) as Read[])
  })
})

describe('typed dates in a workbook', () => {
  test('the apostrophe is saved as the mark of the cell, goes when a number is typed over it, and undo brings it back', async () => {
    const o = await blank()
    await o.set(0, 'A2', "'0123")
    await o.set(0, 'B2', "'=1+1")
    const re = await openBook((await o.save()).blob)
    expect([await detail(re, 1, 0), await detail(re, 1, 1)]).toMatchObject([{ type: 'string', value: '0123', quoted: true }, { type: 'string', value: '=1+1', quoted: true }])
    expect(await (await re.save()).text('xl/styles.xml')).toContain('quotePrefix="1"')
    await re.set(0, 'A2', '7')
    expect((await detail(re, 1)).quoted).toBeUndefined()
    await re.engine.call('xlsx.undo', [])
    expect(await detail(re, 1)).toMatchObject({ value: '0123', quoted: true })
    // (what is replaced in it stays text)
    await re.engine.call('xlsx.replace', [0, '0123', '456'])
    expect(await detail(re, 1)).toMatchObject({ type: 'string', value: '456', quoted: true })
  })

  test('a typed date is undone, redone, saved and read again; filled down it goes on by a day, a time by an hour', async () => {
    const o = await blank()
    await o.engine.call('xlsx.set', [0, [{ r: 1, c: 0, input: '1/2/2025' }, { r: 1, c: 1, input: '12:30' }], { locale: 'en-US' }])
    await o.engine.call('xlsx.undo', [])
    expect((await o.engine.call('xlsx.cell', [0, 1, 0])) ?? null).toBeNull()
    await o.engine.call('xlsx.redo', [])
    const re = await openBook((await o.save()).blob)
    expect([await re.shown(0, 1, 0), await re.shown(0, 1, 1)]).toEqual(['1/2/2025', '12:30'])
    await re.engine.call('xlsx.sheetOp', [0, { op: 'fill', range: { r0: 1, c0: 0, r1: 3, c1: 1 }, dir: 'down', mode: 'auto', src: { r0: 1, c0: 0, r1: 1, c1: 1 } }])
    expect([await re.shown(0, 3, 0), await re.shown(0, 3, 1)]).toEqual(['1/4/2025', '14:30'])
  })

  test('a cell that has a date format keeps it', async () => {
    const styles =
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>` +
      `<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="15" applyNumberFormat="1"/></cellXfs></styleSheet>`
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[{ s: 1 }]]) }], styles }))
    await o.engine.call('xlsx.set', [0, [{ ...at('A1'), input: '3/4' }], { locale: 'en-US', year: YEAR }])
    expect([await formatOf(o, 0), await o.shown(0, 0, 0)]).toEqual(['d-mmm-yy', '4-Mar-26'])
  })

  test('text typed that is a value of the list is entered as picking it enters it, not read as a number, a time or a date', async () => {
    const tail = (ref: string, list: string) => `<dataValidation type="list" showErrorMessage="1" sqref="${ref}"><formula1>"${list}"</formula1></dataValidation>`
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]), tail: `<dataValidations count="3">${tail('A2:B2', '(1),(2)')}${tail('A3:B3', '12:30,13:00')}${tail('A4:B4', '1/2,3/4')}</dataValidations>` }] }))
    const inputs = ['(1)', '12:30', '1/2']
    await o.engine.call('xlsx.set', [0, inputs.map((input, i) => ({ r: i + 1, c: 0, input })), { locale: 'en-US', validate: true }])
    for (let i = 0; i < inputs.length; i++) {
      const l = (await o.engine.call('xlsx.listValues', [0, i + 1, 1])) as { inputs: string[] }
      await o.engine.call('xlsx.set', [0, [{ r: i + 1, c: 1, input: l.inputs[0] }], { year: 0 }])
    }
    for (let i = 0; i < inputs.length; i++) {
      for (const c of [0, 1]) expect(await detail(o, i + 1, c)).toMatchObject({ type: 'string', value: inputs[i] })
    }
  })

  // a list changes how typing is read for the text of a value that is text, and in no other case
  const listStyles =
    `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.000"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>` +
    `<cellXfs count="5"><xf numFmtId="0"/><xf numFmtId="1" applyNumberFormat="1"/><xf numFmtId="9" applyNumberFormat="1"/><xf numFmtId="3" applyNumberFormat="1"/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>`
  const listed = async (stop: boolean) => {
    const tail = (ref: string, source: string) => `<dataValidation type="list"${stop ? ' showErrorMessage="1"' : ''} sqref="${ref}"><formula1>${source}</formula1></dataValidation>`
    const values: [unknown, string][] = [[{ s: 1, v: 2.4 }, 'A1'], [{ s: 2, v: 0.0501 }, 'A2'], [{ s: 3, v: 1234.4 }, 'A3'], [{ s: 4, v: 1.234 }, 'A4'], ['US', 'A5'], ['May', 'A6']]
    return openBook(await book({ sheets: [{ name: 'S', rows: rows(values.map(([v]) => [v as never])), tail: `<dataValidations count="6">${values.map(([, a], i) => tail(`C${i + 1}:D${i + 1}`, `$${a[0]}$${a.slice(1)}`)).join('')}</dataValidations>` }], styles: listStyles }))
  }
  test('a number typed stays that number where a listed one shows alike, and the case of a text stays as typed', async () => {
    const typed: [row: number, input: string, locale: string, type: string, value: string][] = [
      [0, '2', 'en-US', 'number', '2'],
      [1, '5%', 'en-US', 'number', '0.05'],
      [2, '1,234', 'en-US', 'number', '1234'],
      [2, '1,234', 'de-DE', 'number', '1.234'],
      [3, '1.234', 'de-DE', 'number', '1234'],
      [4, 'us', 'en-US', 'string', 'us'],
      [5, 'may', 'en-US', 'string', 'may'],
    ]
    for (const stop of [true, false]) {
      for (const [row, input, locale, type, value] of typed) {
        const o = await listed(stop)
        // (typed, and pasted over two cells)
        await o.engine.call('xlsx.set', [0, [{ r: row, c: 2, input }], { locale }])
        await o.engine.call('xlsx.set', [0, [{ r: row, c: 2, input }, { r: row, c: 3, input }], { locale }])
        for (const c of [2, 3]) expect([input, locale, await detail(o, row, c)]).toMatchObject([input, locale, { type, value }])
      }
    }
  })

  test('a text of the list is kept as typed, also pasted and on a list that does not stop others', async () => {
    const list = `<dataValidation type="list" sqref="A2:B4"><formula1>"(1),12:30,1/2"</formula1></dataValidation>`
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]), tail: `<dataValidations count="1">${list}</dataValidations>` }] }))
    const texts = ['(1)', '12:30', '1/2']
    await o.engine.call('xlsx.set', [0, texts.flatMap((input, i) => [{ r: i + 1, c: 0, input }, { r: i + 1, c: 1, input }]), { locale: 'en-US' }])
    for (const [i, value] of texts.entries()) for (const c of [0, 1]) expect(await detail(o, i + 1, c)).toMatchObject({ type: 'string', value })
  })

  // what a stop list and one without accept and store, where the typed text is what a listed number or date shows
  test('the shown text of a listed date or number is that value, in any locale, unless it is a plain number', async () => {
    const styles =
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="3"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/><numFmt numFmtId="165" formatCode="h:mm"/><numFmt numFmtId="166" formatCode="\(0\)"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>` +
      `<cellXfs count="5"><xf numFmtId="0"/><xf numFmtId="164" applyNumberFormat="1"/><xf numFmtId="16" applyNumberFormat="1"/><xf numFmtId="165" applyNumberFormat="1"/><xf numFmtId="166" applyNumberFormat="1"/></cellXfs></styleSheet>`
    // 1 February 2025 shown 01/02/2025; 5 January 2024 shown 5-Jan; a day and 9:00 shown 9:00; 1 shown (1); then the
    // same text 01/02/2025 again, held by a text cell
    const listed: [shown: string, value: number][] = [['01/02/2025', 45689], ['5-Jan', 45296], ['9:00', 45658.375], ['(1)', 1]]
    const values = rows([[{ s: 1, v: 45689 }], [{ s: 2, v: 45296 }], [{ s: 3, v: 45658.375 }], [{ s: 4, v: 1 }], ['01/02/2025']])
    for (const stop of [true, false]) {
      const tail = `<dataValidations count="1"><dataValidation type="list"${stop ? ' showErrorMessage="1"' : ''} sqref="C1:C9"><formula1>$A$1:$A$5</formula1></dataValidation></dataValidations>`
      for (const locale of ['en-US', 'zh-CN', 'en-GB']) {
        const o = await openBook(await book({ sheets: [{ name: 'S', rows: values, tail }], styles }))
        await o.engine.call('xlsx.set', [0, listed.map(([input], i) => ({ r: i, c: 2, input })), { locale, validate: true }])
        for (const [i, [shown, value]] of listed.entries()) expect([stop, locale, shown, Number((await detail(o, i, 2)).value)]).toEqual([stop, locale, shown, value])
      }
    }
  })

  test('a listed text stays that text, typed or picked, whatever it looks like', async () => {
    const texts = ['0123', '50%', '2', 'TRUE', '1/2/2025']
    for (const stop of [true, false]) {
      const tail = `<dataValidations count="1"><dataValidation type="list"${stop ? ' showErrorMessage="1"' : ''} sqref="C1:D9"><formula1>$A$1:$A$5</formula1></dataValidation></dataValidations>`
      const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(texts.map((t) => [t])), tail }] }))
      const l = (await o.engine.call('xlsx.listValues', [0, 0, 2])) as { inputs: string[] }
      await o.engine.call('xlsx.set', [0, texts.map((input, r) => ({ r, c: 2, input })), { locale: 'en-US', validate: true }])
      // (as the dropdown enters them)
      await o.engine.call('xlsx.set', [0, l.inputs.map((input, r) => ({ r, c: 3, input })), { year: 0 }])
      for (const [r, value] of texts.entries()) for (const c of [2, 3]) expect([stop, await detail(o, r, c)]).toMatchObject([stop, { type: 'string', value }])
    }
  })

  test('where a list holds the number 2 and the text "2", the first of them decides, also for 20,000 pasted', async () => {
    for (const [held, type] of [[[2, '2'], 'number'], [['2', 2], 'string']] as const) {
      const tail = '<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="C1:C20000"><formula1>$A$1:$A$2</formula1></dataValidation></dataValidations>'
      const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(held.map((v) => [v])), tail }] }))
      await o.engine.call('xlsx.set', [0, Array.from({ length: 20_000 }, (_, r) => ({ r, c: 2, input: '2' })), { locale: 'en-US' }])
      for (const r of [0, 9999, 19_999]) expect(await detail(o, r, 2)).toMatchObject({ type, value: '2' })
    }
  })

  // every form that is read since #199: none gets past a list
  const forms = [
    '12:30', '13:45:10', '1:30 PM', '1:30:00 am', '1/2', '12/31', 'Jan 5', '5-Jan', 'Mar-25', '1-Jan-2025', 'January 5, 2025', '2025/01/02', '2025-01-02',
    '1/2/2025', '1/2/25', '1/2/2025 1:30 PM', '(100)', '($5)', '0 1/2', '1 1/2', '5 %', '+1+1', '-5+3', '-10-20', "'0123",
  ]

  test('a form read since #199 meets a list: kept where the list holds it, refused by one that does not, read without a stop', async () => {
    const held = forms.map((f) => f.replace(/^'/, ''))
    const list = (ref: string, source: string, stop: boolean) => `<dataValidation type="list"${stop ? ' showErrorMessage="1"' : ''} sqref="${ref}"><formula1>${source}</formula1></dataValidation>`
    const tail = `<dataValidations count="${forms.length * 3}">${forms.map((_, i) => list(`C${i + 1}`, `$A$${i + 1}`, true) + list(`D${i + 1}`, '$B$1', true) + list(`E${i + 1}`, '$B$1', false)).join('')}</dataValidations>`
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(held.map((t, i) => (i ? [t] : [t, 'other']))), tail }] }))
    const set = (r: number, c: number, input: string) => o.engine.call('xlsx.set', [0, [{ r, c, input }], { locale: 'en-US', year: YEAR, validate: true }])
    const cell = async (r: number, c: number) => {
      const d = await detail(o, r, c)
      return [d?.type, d?.value, d?.formula, await formatOf(o, r, c)]
    }
    for (const [r, input] of forms.entries()) {
      await set(r, 2, input)
      expect([input, (await detail(o, r, 2)).type, (await detail(o, r, 2)).value]).toEqual([input, 'string', held[r]])
      expect([input, await set(r, 3, input).then(() => 'taken', () => 'refused')]).toEqual([input, 'refused'])
      await set(r, 4, input)
      await set(r, 5, input)
      expect([input, ...(await cell(r, 4))]).toEqual([input, ...(await cell(r, 5))])
    }
  })

  test('a sum-like text of a list typed in the rule is kept, typed, pasted over two cells or picked', async () => {
    const tail = `<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="A2:C3"><formula1>"-10-20,20-30"</formula1></dataValidation></dataValidations>`
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]), tail }] }))
    await o.engine.call('xlsx.set', [0, [{ r: 1, c: 0, input: '-10-20' }], { validate: true }])
    await o.engine.call('xlsx.set', [0, [{ r: 2, c: 0, input: '-10-20' }, { r: 2, c: 1, input: "'-10-20" }]])
    await o.engine.call('xlsx.set', [0, [{ r: 1, c: 1, input: '-10-20' }], { year: 0 }])
    for (const [r, c] of [[1, 0], [1, 1], [2, 0], [2, 1]]) expect(await detail(o, r, c)).toMatchObject({ type: 'string', value: '-10-20' })
  })

  test('a listed text that itself begins with an apostrophe is kept, unless the list shows what follows one', async () => {
    const tail = (ref: string, source: string) => `<dataValidation type="list" showErrorMessage="1" sqref="${ref}"><formula1>${source}</formula1></dataValidation>`
    // ("'90s" beside "90s"; "'90s" alone; "'s" and a lone apostrophe)
    const lists = `<dataValidations count="3">${tail('C1:D1', '$A$1:$A$2')}${tail('C2:D2', '$A$1')}${tail('C3:D3', `"'s,'"`)}</dataValidations>`
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([["'90s"], ['90s']]), tail: lists }] }))
    const typed = [{ r: 0, c: 2, input: "'90s" }, { r: 1, c: 2, input: "'90s" }, { r: 2, c: 2, input: "'s" }, { r: 2, c: 3, input: "'" }]
    await o.engine.call('xlsx.set', [0, typed, { validate: true }])
    // (the apostrophe marks the text that follows where the list shows that: "90s", not the other value)
    expect([await detail(o, 0, 2), await detail(o, 1, 2), await detail(o, 2, 2), await detail(o, 2, 3)]).toMatchObject([{ value: '90s', quoted: true }, { value: "'90s" }, { value: "'s" }, { value: "'" }])
    for (const c of [[1, 2], [2, 2], [2, 3]]) expect((await detail(o, c[0], c[1])).quoted).toBeUndefined()
  })

  test('a formula that reads a cell or calls a function, and one typed with "=", pass a list as before', async () => {
    const tail = `<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="C1:C4"><formula1>"a,b"</formula1></dataValidation></dataValidations>`
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]), tail }] }))
    const inputs = ['=1+1', '+A1+1', '-A1', '@SUM(A1:A1)']
    await o.engine.call('xlsx.set', [0, inputs.map((input, r) => ({ r, c: 2, input })), { validate: true }])
    for (const r of inputs.keys()) expect((await detail(o, r, 2)).formula).toBeDefined()
  })

  test('a list along a row: the first of the range is taken, also with relative references', async () => {
    const styles =
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="d-mmm"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>` +
      `<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>`
    const tail = `<dataValidations count="2"><dataValidation type="list" sqref="A3:C3"><formula1>A1:B1</formula1></dataValidation><dataValidation type="list" sqref="A4"><formula1>$A$1:$D$2</formula1></dataValidation></dataValidations>`
    // 5 January of 2024, 2025, 2023 along row 1; a 2 x 4 block with row 2 below it
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[{ s: 1, v: 45296 }, { s: 1, v: 45662 }, null, { s: 1, v: 44931 }], [{ s: 1, v: 44931 }]]), tail }], styles }))
    await o.engine.call('xlsx.set', [0, [0, 1, 2].map((c) => ({ r: 2, c, input: '5-Jan' })).concat({ r: 3, c: 0, input: '5-Jan' }), { locale: 'en-US', year: YEAR }])
    expect(await Promise.all([[2, 0], [2, 1], [2, 2], [3, 0]].map(async ([r, c]) => (await detail(o, r, c)).value))).toEqual(['45296', '45662', '44931', '45296'])
  })

  test('of two values that show alike the first is taken', async () => {
    const styles =
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="d-mmm"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>` +
      `<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>`
    const tail = `<dataValidations count="2"><dataValidation type="list" showErrorMessage="1" sqref="C1"><formula1>$A$1:$A$2</formula1></dataValidation><dataValidation type="list" showErrorMessage="1" sqref="C2"><formula1>$B$1:$B$2</formula1></dataValidation></dataValidations>`
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[{ s: 1, v: 45296 }, '5-Jan'], [{ s: 1, v: 45662 }, { s: 1, v: 45296 }]]), tail }], styles }))
    await o.engine.call('xlsx.set', [0, [{ ...at('C1'), input: '5-Jan' }, { ...at('C2'), input: '5-Jan' }], { locale: 'en-US', validate: true }])
    expect([(await detail(o, 0, 2)).value, (await detail(o, 1, 2)).type, (await detail(o, 1, 2)).value]).toEqual(['45296', 'string', '5-Jan'])
  })

  test('a list with relative references: each cell is checked against its own range', async () => {
    const styles =
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="d-mmm"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>` +
      `<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>`
    const tail = `<dataValidations count="1"><dataValidation type="list" sqref="C1:C4"><formula1>A1:A2</formula1></dataValidation></dataValidations>`
    // 5 January of 2024, 2025 (twice) and 2023
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[{ s: 1, v: 45296 }], [null], [{ s: 1, v: 45662 }], [{ s: 1, v: 44931 }]]), tail }], styles }))
    await o.engine.call('xlsx.set', [0, [0, 1, 2, 3].map((r) => ({ r, c: 2, input: '5-Jan' })), { locale: 'en-US', year: YEAR }])
    // (C2's range holds A3; C1's and C3's their own first cell)
    expect(await Promise.all([0, 1, 2, 3].map(async (r) => (await detail(o, r, 2)).value))).toEqual(['45296', '45662', '45662', '44931'])
  })

  test('a value picked over a text typed after an apostrophe takes the mark away', async () => {
    const o = await blank()
    await o.set(0, 'A2', "'0123")
    await o.set(0, 'B2', "'x")
    // (as the dropdown enters a value)
    await o.engine.call('xlsx.set', [0, [{ r: 1, c: 0, input: '5' }, { r: 1, c: 1, input: 'Yes' }], { year: 0 }])
    expect([await detail(o, 1, 0), await detail(o, 1, 1)].map((d) => [d.value, d.quoted])).toEqual([['5', undefined], ['Yes', undefined]])
  })

  test('a phone number written with "+" and dashes stays text; a sum that starts with a sign is a formula', async () => {
    const phones = ['+1-800-555-1234', '+84-91-234-5678', '+84-912345678', '+1-8005551234', '+1-(800)-555-1234', '+1-800 555 1234']
    const sums = ['+1+1', '-5+3', '+3-4', '+1-2-3', '+100-50-25', '+12-34-56', '+358-9-123', '+49-30/1234567']
    expect(await read([...phones, ...sums].map((s): Read => [s, '', '']), 'en-US')).toEqual([...phones.map((s): Read => [s, 'string', s]), ...sums.map((s): Read => [s, 'formula', `=${s}`])])
  })

  test('the editor of a cell starts with what reads as its value again', () => {
    const text = (serial: number, fmt: string, shown: string, locale?: string) => dateEditText(serial, fmt, shown, { date1904: false, locale, year: YEAR })
    expect(text(45659, 'd-mmm', '2-Jan', 'en-US')).toBe('1/2/2025')
    expect(text(45659, 'dd/mm/yyyy', '02/01/2025', 'en-US')).toBe('1/2/2025')
    expect(text(45659, 'yyyy-mm-dd', '2025-01-02', 'de-DE')).toBe('02.01.2025')
    expect(text(time(13, 30), 'h:mm', '13:30', 'en-US')).toBe('1:30:00 PM')
    expect(text(45659 + time(13, 30), 'm/d/yyyy h:mm', '1/2/2025 13:30', 'de-DE')).toBe('02.01.2025 13:30:00')
    // without a locale: what is shown where it reads back, else year-month-day
    expect(text(45659, 'dd/mm/yyyy', '02/01/2025')).toBe('02/01/2025')
    expect(text(45659, 'm/d/yyyy', '1/2/2025')).toBe('2025-01-02')
    expect(text(45659, 'd-mmm', '2-Jan')).toBe('2025-01-02')
    expect(text(1.5, '[h]:mm', '36:00', 'en-US')).toBeUndefined()
  })
})

// Date data differs between engines and their versions, and the test runs in one: whatever it has, this holds.
const TAGS = ('af am ar ar-AE ar-EG ar-SA as az be bg bn bn-IN bs ca cs cy da de de-AT de-CH el en en-AU en-CA en-GB en-IE en-IN en-NZ en-US en-ZA es es-AR es-CL es-CO es-ES es-MX es-US et eu fa fa-IR fi fil fr fr-BE fr-CA fr-CH ga gl gu ha he hi hr hr-HR hu hy id ig is it it-CH ja ka kk km kn ko ko-KR ky lo lt lv mk ml mn mr ms my nb ne nl nl-BE nn no or pa pl ps pt pt-BR pt-PT ro ru ru-RU sk sl so sq sr sr-Latn sr-RS sv sv-SE sw ta te th th-TH tk tr uk ur uz vi yo zh zh-CN zh-HK zh-TW zu').split(' ')

describe('a date edited again, in every locale', () => {
  const values: [serial: number, fmt: string][] = [
    [45984, 'm/d/yyyy'],
    [45659, 'd-mmm'],
    [47483, 'mmm-yy'],
    [45984 + time(13, 45), 'm/d/yyyy h:mm'],
    [45984 + time(0, 5, 9), 'yyyy-mm-dd hh:mm:ss'],
    [time(23, 59, 59), 'h:mm:ss'],
    [time(12, 0), 'h:mm'],
  ]
  test('what its editor starts with reads back as the same value', async () => {
    const tags = Intl.DateTimeFormat.supportedLocalesOf(TAGS)
    expect(tags.length).toBeGreaterThan(50)
    const o = await blank()
    const wrong: unknown[] = []
    let r = 1
    for (const locale of [undefined, ...tags]) {
      const texts = values.map(([serial, fmt]) => dateEditText(serial, fmt, 'shown', { date1904: false, locale, year: YEAR }))
      await o.engine.call('xlsx.set', [0, texts.map((input, c) => ({ r, c, input: input ?? '' })), { ...(locale ? { locale } : {}), year: YEAR }])
      for (const [c, [serial]] of values.entries()) {
        const d = await detail(o, r, c)
        if (d?.type !== 'number' || Math.round(Number(d.value) * 86400) !== Math.round(serial * 86400)) wrong.push([locale, serial, texts[c], d?.value])
      }
      r++
    }
    expect(wrong).toEqual([])
  })

  test("the locale's own short date is read with what it ends with (hr-HR, bg-BG)", () => {
    for (const locale of ['hr-HR', 'bg-BG']) {
      const short = new Intl.DateTimeFormat(locale, { dateStyle: 'short', timeZone: 'UTC' }).format(Date.UTC(2025, 10, 23)).replace(/\b25\b/, '2025').replace(/\u200f/g, '')
      expect([locale, readDateTime(short, { date1904: false, locale, year: YEAR })?.serial]).toEqual([locale, 45984])
    }
  })
})

describe('typed dates in a shared session', () => {
  const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
  const SAMPLE = `${import.meta.dir}/../playground/public/samples/sample.xlsx`
  /** `delay`: how long its messages take, which decides whose edit of two made at once reaches the hub first */
  const peer = async (hub: CollabHub, bytes: Uint8Array, name: string, delay = 1) => {
    const client = await DocumentClient.open(new Blob([bytes as BlobPart]), { worker: false })
    await client.call('xlsx.load', 0)
    await sleep(30)
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => delay), room: 'x', user: { name } }) }
  }
  const settle = async (cs: Collab[]) => {
    for (let i = 0; i < 300; i++) {
      await sleep(10)
      await Promise.all(cs.map((c) => c.session.idle()))
      if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }

  test('typed by a German user it is the same day for a US user and a server; an edit that says no year is read as before', async () => {
    const bytes = new Uint8Array(await Bun.file(SAMPLE).arrayBuffer())
    const hub = new CollabHub()
    const ann = await peer(hub, bytes, 'Ann')
    const bob = await peer(hub, bytes, 'Bob')
    await settle([ann.collab, bob.collab])
    await ann.client.call('xlsx.set', 0, [{ r: 60, c: 0, input: '2.1.2025' }, { r: 60, c: 1, input: '3.4.' }, { r: 60, c: 2, input: '5 Mär' }], { locale: 'de-DE', year: 2025 })
    await bob.client.call('xlsx.set', 0, [{ r: 61, c: 0, input: '1/2' }], { locale: 'en-US', year: 2024 })
    await bob.client.call('xlsx.set', 0, [{ r: 61, c: 1, input: '1/2' }], { year: 0 })
    await settle([ann.collab, bob.collab])
    const values = async (client: DocumentClient) => Promise.all([[60, 0], [60, 1], [60, 2], [61, 0], [61, 1]].map(async ([r, c]) => (await client.call('xlsx.cell', 0, r, c))?.value))
    const expected = ['45659', '3.4.', '45721', '45293', '1/2']
    expect(await values(ann.client)).toEqual(expected)
    expect(await values(bob.client)).toEqual(expected)
    const log = hub.rooms.get('x')!.log.flatMap((b) => b.ops) as { t: string; year?: number }[]
    expect(log.filter((o) => o.t === 'set').map((o) => o.year)).toEqual([2025, 2024, undefined])
    const server = await DocumentClient.open(new Blob([bytes as BlobPart]), { worker: false })
    await server.call('xlsx.load', 0)
    await sleep(30)
    await compact(server, { batches: hub.rooms.get('x')!.log })
    expect(await values(server)).toEqual(expected)
    for (const p of [ann, bob]) p.collab.close()
  })

  const open = async (bytes: Uint8Array) => {
    const client = await DocumentClient.open(new Blob([bytes as BlobPart]), { worker: false })
    await client.call('xlsx.load', 0)
    await sleep(30)
    return client
  }
  const styles = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="2" applyNumberFormat="1" quotePrefix="1"/></cellXfs></styleSheet>`
  const quoted = async () => new Uint8Array(await (await book({ sheets: [{ name: 'S', rows: rows([[{ s: 1, v: 'x' }]]) }], styles })).arrayBuffer())

  test('a date is read once, where it is typed: replicas with other date data get the same workbook', async () => {
    const english = dateSyntax('en-US')
    // two engines' data for es-US: day first without "mar", month first with it
    const first = { ...english, dayFirst: true, short: 'd/m/yyyy', months: new Map([['mar', 3]]) }
    const second = { ...english, dayFirst: false, short: 'm/d/yyyy', months: new Map<string, number>() }
    const bytes = await quoted()
    const hub = new CollabHub()
    try {
      const ann = await peer(hub, bytes, 'Ann')
      const bob = await peer(hub, bytes, 'Bob')
      await settle([ann.collab, bob.collab])
      syntaxes.set('es-US', first)
      await ann.client.call('xlsx.set', 0, ['1/2/2025', '3/4', '5 mar', '5 xyz', '1/2 13:45'].map((input, c) => ({ r: 1, c, input })), { locale: 'es-US', year: 2025 })
      syntaxes.set('es-US', second)
      await settle([ann.collab, bob.collab])
      const cid = await peer(hub, bytes, 'Cid')
      await settle([ann.collab, bob.collab, cid.collab])
      const server = await open(bytes)
      await compact(server, { batches: hub.rooms.get('x')!.log })
      const all = [ann.client, bob.client, cid.client, server]
      for (const client of all) {
        const values = await Promise.all([0, 1, 2, 3, 4].map(async (c) => (await client.call('xlsx.cell', 0, 1, c))?.value))
        expect(values).toEqual(['45689', '45750', '45721', '5 xyz', '1/2 13:45'])
      }
      expect(new Set(await Promise.all(all.map((c) => c.direct('collab.digest')))).size).toBe(1)
      for (const p of [ann, bob, cid]) p.collab.close()
    } finally {
      syntaxes.delete('es-US')
    }
  })

  test('taking the apostrophe mark off a cell, while another types a percentage, saves one style table everywhere', async () => {
    const bytes = await quoted()
    const hub = new CollabHub()
    const ann = await peer(hub, bytes, 'Ann')
    const bob = await peer(hub, bytes, 'Bob')
    await settle([ann.collab, bob.collab])
    await Promise.all([ann.client.call('xlsx.set', 0, [{ r: 0, c: 0, input: 'abc' }]), bob.client.call('xlsx.set', 0, [{ r: 0, c: 2, input: '50%' }])])
    await settle([ann.collab, bob.collab])
    const table = async (client: DocumentClient) => (await unzip((await client.call('save')) as Blob)).text('xl/styles.xml')
    expect(await table(ann.client)).toBe(await table(bob.client))
    expect(await ann.client.direct('collab.digest')).toBe(await bob.client.direct('collab.digest'))
    for (const p of [ann, bob]) p.collab.close()
  })

  const percent = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="9" applyNumberFormat="1"/></cellXfs></styleSheet>`

  test('a shared edit says what every input was read as: it is applied without a call to Intl', async () => {
    const list = `<dataValidations count="1"><dataValidation type="list" sqref="M2"><formula1>"(1),(2)"</formula1></dataValidation></dataValidations>`
    const bytes = new Uint8Array(await (await book({ sheets: [{ name: 'S', rows: rows([[1], [null, null, null, null, null, null, null, null, null, null, null, null, null, { s: 1 }]]), tail: list }], styles: percent })).arrayBuffer())
    const first = await open(bytes)
    const second = await open(bytes)
    // a decimal comma, a percentage, an amount, "(1,5)", a date, a time, a boolean, an error, after an apostrophe, a "+"
    // formula, a text of the list, and 50 in a cell formatted as a percentage
    const inputs = ['1,5', '12,5 %', '1.234,50 €', '(1,5)', '2.1.2025', '13:45', 'TRUE', '#N/A', "'0123", '+A1*2', 'abc', '=1+', '(1)', '50'].map((input, c) => ({ r: 1, c: input === '(1)' ? 12 : input === '50' ? 13 : c, input }))
    const sheet = first.info.xlsx!.sheets[0].path
    const sent = await first.direct('collab.xlsx.apply', { t: 'set', id: 'a.1', sheet, cells: inputs, locale: 'de-DE', year: 2025 }, 'local')
    const cells = sent.carried!.cells!
    expect(cells.map((c) => c.read?.[0])).toEqual(['n', 'n', 'n', 'n', 'n', 'n', 'b', 'e', "'", 'f', 's', 's', 's', 'n'])
    const { NumberFormat, DateTimeFormat, Locale } = Intl
    const gone = () => {
      throw new Error('Intl was asked')
    }
    try {
      Object.assign(Intl, { NumberFormat: gone, DateTimeFormat: gone, Locale: gone })
      syntaxes.clear()
      await second.direct('collab.xlsx.apply', { t: 'set', id: 'a.1', sheet, cells: JSON.parse(JSON.stringify(cells)), locale: 'fr-CH', year: 2025 }, 'remote')
    } finally {
      Object.assign(Intl, { NumberFormat, DateTimeFormat, Locale })
    }
    const read = (client: DocumentClient) => Promise.all(inputs.map(async ({ r, c }) => await client.call('xlsx.cell', 0, r, c)))
    expect(await read(second)).toEqual(await read(first))
    expect((await read(first)).map((d) => d?.value)).toEqual(['1.5', '0.125', '1234.5', '-1.5', '45659', String(time(13, 45)), 'TRUE', '#N/A', '0123', '2', 'abc', '=1+', '(1)', '0.5'])
    expect(await second.direct('collab.digest')).toBe(await first.direct('collab.digest'))
  })

  test('a reading that is none leaves the input as text, and reads nothing', async () => {
    const o = await open(await quoted())
    const bad: unknown[] = [['n', 'x', ''], ['n', null, ''], ['n', 1, 'x'.repeat(256)], ['n', 1], ['b', 'yes'], ['e', '#WHAT'], ['f'], ['z'], 'n', 7, {}]
    const cells = bad.map((read, c) => ({ r: 1, c, input: '1,5', read: read as never }))
    await o.direct('collab.xlsx.apply', { t: 'set', id: 'a.1', sheet: o.info.xlsx!.sheets[0].path, cells, locale: 'de-DE' }, 'remote')
    for (let c = 0; c < bad.length; c++) expect(await o.call('xlsx.cell', 0, 1, c)).toMatchObject({ type: 'string', value: '1,5' })
  })

  test('an error value from another machine is stored in capitals', async () => {
    const o = await open(await quoted())
    await o.direct('collab.xlsx.apply', { t: 'set', id: 'a.1', sheet: o.info.xlsx!.sheets[0].path, cells: [{ r: 1, c: 0, input: '#n/a', read: ['e', '#n/a'] }] }, 'remote')
    expect(await o.call('xlsx.cell', 0, 1, 0)).toMatchObject({ type: 'error', value: '#N/A' })
  })

  // the value is the author's, read with the format the cell had there: it is not read again with another
  for (const [was, becomes, value, shown] of [['General', '0%', '50', '5000%'], ['0%', 'General', '0.5', '0.5']] as const) {
    for (const firstTyped of [true, false]) {
      test(`50 typed into a ${was} cell while another makes it ${becomes}, the ${firstTyped ? 'entry' : 'format'} arriving first: ${shown} for all`, async () => {
        const bytes = new Uint8Array(await (await book({ sheets: [{ name: 'S', rows: rows([[{ s: was === '0%' ? 1 : 0 }]]) }], styles: percent })).arrayBuffer())
        const hub = new CollabHub()
        const ann = await peer(hub, bytes, 'Ann', firstTyped ? 1 : 100)
        const bob = await peer(hub, bytes, 'Bob', firstTyped ? 100 : 1)
        await settle([ann.collab, bob.collab])
        const type = () => ann.client.call('xlsx.set', 0, [{ r: 0, c: 0, input: '50' }])
        const format = () => bob.client.call('xlsx.format', 0, { r0: 0, c0: 0, r1: 0, c1: 0 }, { numFmt: becomes })
        await Promise.all([type(), format()])
        await settle([ann.collab, bob.collab])
        const order = hub.rooms.get('x')!.log.flatMap((b) => b.ops).map((o) => (o as { t: string }).t)
        expect(order).toEqual(firstTyped ? ['set', 'fmt'] : ['fmt', 'set'])
        for (const p of [ann, bob]) expect((await p.client.call('xlsx.cell', 0, 0, 0))?.value).toBe(value)
        expect(await ann.client.direct('collab.digest')).toBe(await bob.client.direct('collab.digest'))
        for (const p of [ann, bob]) p.collab.close()
      })
    }
  }

  test('a formula typed with "+", "-" or "@" reads the cells meant when rows are inserted at the same moment', async () => {
    const bytes = new Uint8Array(await (await book({ sheets: [{ name: 'S', rows: rows([[1], [10]]) }] })).arrayBuffer())
    const hub = new CollabHub()
    const ann = await peer(hub, bytes, 'Ann')
    const bob = await peer(hub, bytes, 'Bob')
    await settle([ann.collab, bob.collab])
    await Promise.all([
      ann.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 }),
      bob.client.call('xlsx.set', 0, [{ r: 0, c: 1, input: '+A2+1' }, { r: 0, c: 2, input: '-A2' }, { r: 0, c: 3, input: '@SUM(A1:A2)' }]),
    ])
    await settle([ann.collab, bob.collab])
    for (const p of [ann, bob]) expect(await Promise.all([1, 2, 3].map(async (c) => (await p.client.call('xlsx.cell', 0, 1, c))?.formula))).toEqual(['=+A3+1', '=-A3', '=SUM(A2:A3)'])
    for (const p of [ann, bob]) p.collab.close()
  })

  test('the digest tells two copies apart that differ in the apostrophe mark alone', async () => {
    const bytes = await quoted()
    const a = await open(bytes)
    const b = await open(bytes)
    // (a shared edit that says nothing about its input, as an older one, leaves the mark as it is; typing takes it off)
    await a.direct('collab.xlsx.apply', { t: 'set', id: 'a.1', sheet: a.info.xlsx!.sheets[0].path, cells: [{ r: 0, c: 0, input: 'abc' }] }, 'remote')
    await b.call('xlsx.set', 0, [{ r: 0, c: 0, input: 'abc' }])
    expect(await a.direct('collab.digest')).not.toBe(await b.direct('collab.digest'))
  })
})

/**
 * What is typed into a cell is read by one rule and shown by the same: an amount that says two things without a locale
 * (#651), a date in a cell with a number format and Ctrl+; (#709), the signs of the locale in what a cell shows (#733).
 */
import { describe, expect, test } from 'bun:test'
import { CollabHub } from '../src/collab/hub'
import { startCollab, type Collab } from '../src/collab'
import { MemoryTransport } from '../src/collab/transport'
import { currencyFormat } from '../src/core/number-input'
import { DocumentClient } from '../src/core/worker/client'
import { type ShownSigns } from '../src/core/xlsx/numfmt'
import { shownSigns } from '../src/core/xlsx/typed-date'
import { fitNumber } from '../src/core/xlsx/fit'
import { at, book, openBook, rows, type Opened } from './xlsx-builder'

const NBSP = '\u00a0'
/** 25 December 2026 */
const XMAS = 46381

/** number formats 1 to 6 of the styles below */
const [PERCENT, CURRENCY, TEXT, SHORT, FRACTION, CUSTOM] = [1, 2, 3, 4, 5, 6]
const STYLES = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0.00"/><numFmt numFmtId="165" formatCode="m/d/yy"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="7"><xf/><xf numFmtId="9"/><xf numFmtId="164"/><xf numFmtId="49"/><xf numFmtId="14"/><xf numFmtId="12"/><xf numFmtId="165"/></cellXfs></styleSheet>`

const grid = (spec: Parameters<typeof rows>[0]) => book({ styles: STYLES, sheets: [{ name: 'S', rows: rows(spec) }] })
const blank = async () => openBook(await grid([[1]]))
const set = (o: Opened, cells: [string, string][], opts: object = {}) => o.engine.call('xlsx.set', [0, cells.map(([ref, input]) => ({ ...at(ref), input })), opts])
const detail = async (o: Opened, ref: string) => {
  const d = (await o.engine.call('xlsx.cell', [0, at(ref).r, at(ref).c])) as { type: string; value: string; formula?: string } | undefined
  return d && [d.type, d.type === 'number' ? Number(Number(d.value).toFixed(6)) : (d.formula ?? d.value)]
}
/** the texts of column A, as a reader of `signs` is shown them */
const texts = async (o: Opened, signs?: ShownSigns) => ((await o.engine.call('xlsx.block', [0, 0, 100, false, signs])) as { rows: { cells: [number, string][] }[] }).rows.map((r) => r.cells.find((c) => c[0] === 0)?.[1])

describe('an amount with three digits after one point, typed without a locale (#651)', () => {
  test('beside a currency of the other convention it stays the text typed, and is not summed as a thousandth', async () => {
    const o = await blank()
    await set(o, [['A1', '1.500.000 ₫'], ['A2', '100.000 ₫'], ['A3', '₩50.000'], ['A4', '=SUM(A1:A3)']])
    expect([await detail(o, 'A1'), await detail(o, 'A2'), await detail(o, 'A3')]).toEqual([['string', '1.500.000 ₫'], ['string', '100.000 ₫'], ['string', '₩50.000']])
    expect((await texts(o))[3]).toBe('0')
  })

  test('the cases beside it', async () => {
    const cases = ['€1.500', '-€1.500', '(1.500 €)', '¥250.000', '₽1.000', '100.00 ₫', '100.0000 ₫', '0.500 ₫', '1234.500 ₫', '100,000 ₫', '$1.500', '£1.500', '1.500']
    const o = await blank()
    await set(o, cases.map((x, i) => [`A${i + 1}`, x]))
    const got = []
    for (let i = 0; i < cases.length; i++) got.push((await detail(o, `A${i + 1}`))![1])
    expect(got).toEqual(['€1.500', '-€1.500', '(1.500 €)', '¥250.000', '₽1.000', 100, 100, 0.5, 1234.5, 100000, 1.5, 1.5, 1.5])
  })

  test('a locale decides, and a field of a file is read as it was', async () => {
    const o = await blank()
    await set(o, [['A1', '100.000 ₫']], { locale: 'vi-VN' })
    await set(o, [['A2', '100.000 ₫']], { locale: 'en-US' })
    await set(o, [['A3', '100.000 ₫']], { year: 0 })
    expect([(await detail(o, 'A1'))![1], (await detail(o, 'A2'))![1], (await detail(o, 'A3'))![1]]).toEqual([100000, 100, 100])
  })
})

describe('a date typed into a cell with a number format (#709)', () => {
  const styled = () => grid([[{ s: PERCENT }, { s: CURRENCY }, { s: TEXT }, { s: SHORT }, { s: FRACTION }]])

  test('is the date, in a date format; a Text cell keeps the text', async () => {
    const o = await openBook(await styled())
    await set(o, [['A1', '25/12/2026'], ['B1', '25/12/2026'], ['C1', '25/12/2026'], ['D1', '25/12/2026']], { year: 2026 })
    expect([await detail(o, 'A1'), await detail(o, 'B1'), await detail(o, 'C1'), await detail(o, 'D1')]).toEqual([['number', XMAS], ['number', XMAS], ['string', '25/12/2026'], ['number', XMAS]])
    const [row] = ((await o.engine.call('xlsx.block', [0, 0, 1])) as { rows: { cells: [number, string][] }[] }).rows
    // (a cell that has a date format keeps it)
    expect(row.cells.map((c) => c[1])).toEqual(['25/12/2026', '25/12/2026', '25/12/2026', '12/25/2026', ''])
    await set(o, [['F1', '=A1+1']])
    // (the next day, where it was #VALUE!)
    expect(((await o.engine.call('xlsx.block', [0, 0, 1])) as any).rows[0].cells.find((c: any[]) => c[0] === 5)[1]).toBe('26/12/2026')
  })

  test('a time and a date with a time as well; 1/2 in a fraction cell is a half, and a field of a file no date', async () => {
    const o = await openBook(await grid([[{ s: PERCENT }, { s: PERCENT }, { s: FRACTION }, { s: PERCENT }]]))
    await set(o, [['A1', '12:30'], ['B1', '25/12/2026 06:00'], ['C1', '1/2']], { year: 2026 })
    await set(o, [['D1', '25/12/2026']], { year: 0 })
    expect([await detail(o, 'A1'), await detail(o, 'B1'), await detail(o, 'C1'), await detail(o, 'D1')]).toEqual([['number', 0.520833], ['number', XMAS + 0.25], ['number', 0.5], ['string', '25/12/2026']])
  })

  test('a value given with its input is written as it is, whatever the cell and the locale; a Text cell holds the text', async () => {
    const o = await openBook(await styled())
    const cells = ['A1', 'B1', 'C1'].map((ref) => ({ ...at(ref), input: '25.12.2026', value: XMAS }))
    await o.engine.call('xlsx.set', [0, cells, { locale: 'de-DE' }])
    expect([await detail(o, 'A1'), await detail(o, 'B1'), await detail(o, 'C1')]).toEqual([['number', XMAS], ['number', XMAS], ['string', '25.12.2026']])
  })
})

describe('cells show the signs of the locale (#733)', () => {
  const de = shownSigns('de-DE')!
  const vi = shownSigns('vi-VN')!

  test('the signs are those typed text is read with', () => {
    expect([de, vi, shownSigns('en-US'), shownSigns('fr-FR')!.group, shownSigns('de_DE'), shownSigns(undefined)]).toEqual([
      { decimal: ',', group: '.', date: 'dd.mm.yyyy' },
      { decimal: ',', group: '.', date: 'd/m/yyyy' },
      { decimal: '.', group: ',', date: 'm/d/yyyy' },
      NBSP,
      undefined,
      undefined,
    ])
  })

  test('the rows of the issue: the file keeps numbers and format codes', async () => {
    const o = await openBook(await grid([[null], [null], [null], [{ s: SHORT, v: XMAS }], [{ s: CUSTOM, v: XMAS }]]))
    await set(o, [['A1', '1234567,5'], ['A2', '0,5'], ['A3', '1.234.567,50 €']], { locale: 'de-DE' })
    expect(await texts(o, de)).toEqual(['1234567,5', '0,5', '1.234.567,50 €', '25.12.2026', '12/25/26'])
    expect(await texts(o)).toEqual(['1234567.5', '0.5', '1,234,567.50 €', '12/25/2026', '12/25/26'])
    expect(await texts(o, shownSigns('fr-FR'))).toEqual(['1234567,5', '0,5', `1${NBSP}234${NBSP}567,50 €`, '25/12/2026', '12/25/26'])
    // (the short date given now is the built-in one too, and saved as such)
    await o.engine.call('xlsx.format', [0, { r0: 4, c0: 0, r1: 4, c1: 0 }, { numFmt: 'm/d/yyyy' }])
    expect((await texts(o, de))[4]).toBe('25.12.2026')
    expect((await (await openBook((await o.save()).blob)).engine.call('xlsx.block', [0, 4, 5, false, de]) as any).rows[0].cells[0][1]).toBe('25.12.2026')
  })

  test('every part of a format that writes a sign; what the format writes as text stays', async () => {
    const formats: [string, number, string][] = [
      ['0.00', 1.5, '1,50'],
      ['#,##0', 1234567, '1.234.567'],
      ['0.0%', 0.125, '12,5%'],
      ['0.00E+00', 1234.5, '1,23E+03'],
      ['"No. "0.0', 5, 'No. 5,0'],
      ['0\\.0', 12, '1.2'],
      ['mm:ss.0', 0.5 / 86400, '00:00,5'],
      ['dd.mm.yyyy', XMAS, '25.12.2026'],
      ['General" kg"', 2.5, '2,5 kg'],
      ['@', 2.5, '2,5'],
      ['# ?/?', 1.5, '1 1/2'],
      ['General', 1.5e21, '1,5E+21'],
    ]
    const o = await openBook(await grid(formats.map(() => [null])))
    await o.engine.call('xlsx.set', [0, formats.map(([, v], r) => ({ r, c: 0, input: String(v), value: v }))])
    for (const [r, [fmt]] of formats.entries()) if (fmt !== '@') await o.engine.call('xlsx.format', [0, { r0: r, c0: 0, r1: r, c1: 0 }, { numFmt: fmt }])
    expect(await texts(o, de)).toEqual(formats.map((x) => x[2]))
  })

  test('the clipboard text is read back as the same values; a CSV keeps the point', async () => {
    const o = await blank()
    await set(o, [['A1', '1,5'], ['A2', '1.234,50 €'], ['A3', '12,5%'], ['A4', '25.12.2026']], { locale: 'de-DE' })
    const clip = (await o.engine.call('xlsx.copy', [0, { r0: 0, c0: 0, r1: 3, c1: 0 }, false, de])) as { text: string }
    expect(clip.text).toBe('1,5\n1.234,50 €\n12,5%\n25.12.2026')
    await set(o, clip.text.split('\n').map((x, i) => [`B${i + 1}`, x]), { locale: 'de-DE' })
    for (let i = 1; i <= 4; i++) expect(await detail(o, `B${i}`)).toEqual(await detail(o, `A${i}`))
    const csv = await ((await o.engine.call('xlsx.text', [0, ','])) as Blob).text()
    expect(csv.split(/\r?\n/)[0]).toBe('1.5,1.5')
    expect(csv).toContain('"1,234.50 €"')
  })

  test('Find finds what is shown, and Replace changes a number as its reader types it', async () => {
    const o = await blank()
    await set(o, [['A1', '1,5'], ['A2', '2,25'], ['A3', '1.234,5'], ['A4', '12,5%']], { locale: 'de-DE' })
    const find = async (q: string, shown?: ShownSigns) => ((await o.engine.call('xlsx.find', [0, q, { shown }])) as { r: number }[]).map((m) => m.r)
    expect([await find('1,5', de), await find('1.5', de), await find('1.5')]).toEqual([[0], [], [0]])
    const replace = (q: string, by: string, r: number) => o.engine.call('xlsx.replace', [0, q, by, { shown: de }, { r, c: 0 }])
    await replace('1,5', '3,75', 0)
    // (a thousand as its reader writes one, never one and a bit)
    await replace('2,25', '1.500', 1)
    // (a point that groups nothing: no number to this reader, so text, as typed)
    await replace('1234,5', '1.5', 2)
    await replace('12,5', '7,5', 3)
    expect([await detail(o, 'A1'), await detail(o, 'A2'), await detail(o, 'A3'), await detail(o, 'A4')]).toEqual([['number', 3.75], ['number', 1500], ['string', '1.5'], ['number', 0.075]])
    // (and not a thousand and a half for one and a half with a currency sign)
    await replace('3,75', '1,500 €', 0)
    expect(await detail(o, 'A1')).toEqual(['string', '1,500 €'])
    await set(o, [['A5', '1234567']], { locale: 'fr-FR' })
    await o.engine.call('xlsx.format', [0, { r0: 4, c0: 0, r1: 4, c1: 0 }, { numFmt: '#,##0' }])
    expect(await find('1 234 567', shownSigns('fr-FR'))).toEqual([4])
  })

  test('a filter lists what the cells show and keeps what the file names; a list of values likewise', async () => {
    const o = await openBook(
      await book({ sheets: [{ name: 'S', rows: rows([['h'], [1.5], [1234.5]]), tail: '<dataValidations count="1"><dataValidation type="list" sqref="B1"><formula1>$A$2:$A$3</formula1></dataValidation></dataValidations>' }] }),
    )
    await o.engine.call('xlsx.sheetOp', [0, { op: 'filter', range: { r0: 0, c0: 0, r1: 2, c1: 0 } }])
    const f = (await o.engine.call('xlsx.filterValues', [0, 0, de])) as { values: string[]; labels?: string[] }
    expect([f.values, f.labels]).toEqual([['1.5', '1234.5'], ['1,5', '1234,5']])
    expect(((await o.engine.call('xlsx.filterValues', [0, 0])) as { labels?: string[] }).labels).toBeUndefined()
    const l = (await o.engine.call('xlsx.listValues', [0, 0, 1, de])) as { values: string[]; inputs: string[] }
    expect(l.values).toEqual(['1,5', '1234,5'])
    await o.engine.call('xlsx.set', [0, [{ r: 0, c: 1, input: l.inputs[1] }], { locale: 'de-DE', validate: true }])
    expect(await detail(o, 'B1')).toEqual(['number', 1234.5])
  })

  test('Replace leaves a number a number in every locale, whatever its signs are', async () => {
    const locales = ['de-DE', 'de-CH', 'en-US', 'en-IN', 'fr-FR', 'vi-VN', 'ar', 'ar-EG', 'ar-SA', 'fa', 'fa-AF', 'ps', 'bn-BD', 'mr-IN', 'sv-SE', 'nb-NO', 'ru-RU', 'he-IL', 'ja-JP']
    for (const locale of locales) {
      const signs = shownSigns(locale)!
      const o = await blank()
      // (a percentage, a plain number, one below zero)
      await o.engine.call('xlsx.set', [0, [{ r: 0, c: 0, input: 'x', value: 1.5 }, { r: 1, c: 0, input: 'x', value: -12.5 }, { r: 2, c: 0, input: 'x', value: 0.125 }]])
      await o.engine.call('xlsx.format', [0, { r0: 2, c0: 0, r1: 2, c1: 0 }, { numFmt: '0.0%' }])
      await o.engine.call('xlsx.replace', [0, '5', '7', { shown: signs }])
      expect([locale, await detail(o, 'A1'), await detail(o, 'A2'), await detail(o, 'A3')]).toEqual([locale, ['number', 1.7], ['number', -12.7], ['number', 0.127]])
    }
  })

  test('the text a list shows its reader is taken when typed, and is the value; a list that stops others too', async () => {
    const styles = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="164" formatCode="0.00 &quot;kg&quot;"/><numFmt numFmtId="165" formatCode="#,##0.00 &quot;€&quot;"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="3"><xf/><xf numFmtId="164"/><xf numFmtId="165"/></cellXfs></styleSheet>`
    const list = '<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="C1:C4"><formula1>$A$1:$A$3</formula1></dataValidation></dataValidations>'
    const file = () => book({ styles, sheets: [{ name: 'S', rows: rows([[{ s: 1, v: 1.5 }], [{ s: 1, v: 1234.5 }], [{ s: 2, v: 1234.567 }]]), tail: list }] })
    for (const [locale, typed] of [['de-DE', ['1,50 kg', '1234,50 kg', '1.234,57 €']], ['fr-FR', ['1,50 kg', '1234,50 kg', '1 234,57 €']]] as const) {
      const o = await openBook(await file())
      const l = (await o.engine.call('xlsx.listValues', [0, 0, 2, shownSigns(locale)])) as { values: string[] }
      expect(l.values.map((x) => x.replaceAll(NBSP, ' '))).toEqual([...typed])
      for (const [i, input] of typed.entries()) await o.engine.call('xlsx.set', [0, [{ r: i, c: 2, input }], { locale, validate: true }])
      // (a label that reads as a number is that number, as typed text of a list always was)
      expect([await detail(o, 'C1'), await detail(o, 'C2'), await detail(o, 'C3')]).toEqual([['number', 1.5], ['number', 1234.5], ['number', 1234.57]])
      await expect(o.engine.call('xlsx.set', [0, [{ r: 3, c: 2, input: '1,60 kg' }], { locale, validate: true }])).rejects.toThrow()
    }
  })

  test('a label with room at its ends, as an accounting format leaves, is the value too', async () => {
    const styles = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="_(* #,##0.00 &quot;St&quot;_)"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf numFmtId="164"/></cellXfs></styleSheet>`
    const tail = '<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="C1:C4"><formula1>$A$1:$A$2</formula1></dataValidation></dataValidations>'
    const o = await openBook(await book({ styles, sheets: [{ name: 'S', rows: rows([[{ s: 1, v: 7 }], [{ s: 1, v: 1241.5 }]]), tail }] }))
    const [, label] = ((await o.engine.call('xlsx.listValues', [0, 0, 2, shownSigns('de-DE')])) as { values: string[] }).values
    expect(label.trim()).toBe('1.241,50 St')
    for (const [r, input] of [label, label.trim()].entries()) await o.engine.call('xlsx.set', [0, [{ r, c: 2, input }], { locale: 'de-DE', validate: true }])
    expect([await detail(o, 'C1'), await detail(o, 'C2')]).toEqual([['number', 1241.5], ['number', 1241.5]])
    await expect(o.engine.call('xlsx.set', [0, [{ r: 2, c: 2, input: '1.241,60 St' }], { locale: 'de-DE', validate: true }])).rejects.toThrow()
  })

  test('in a number format, two numbers without a year are no day: with a slash a fraction (#1280)', async () => {
    const texts = ['1/2', '3-4', '12/31', '1-2', '5-Jan', 'Jan 5', '1/2/2026']
    const o = await openBook(await grid([texts.map(() => ({ s: CURRENCY }))]))
    await o.engine.call('xlsx.set', [0, texts.map((input, c) => ({ r: 0, c, input })), { year: 2026 }])
    const got = []
    for (let c = 0; c < texts.length; c++) got.push((await detail(o, `${'ABCDEFG'[c]}1`))![0])
    expect(got).toEqual(['number', 'string', 'number', 'string', 'number', 'number', 'number'])
    expect([await detail(o, 'A1'), await detail(o, 'C1')]).toEqual([['number', 0.5], ['number', 0.387097]])
  })

  test('a space typed finds and replaces the no-break one between thousands', async () => {
    const o = await blank()
    const fr = shownSigns('fr-FR')!
    await set(o, [['A1', `a 1${NBSP}000`]])
    expect(((await o.engine.call('xlsx.find', [0, '1 000', { shown: fr }])) as unknown[]).length).toBe(1)
    const res = (await o.engine.call('xlsx.replace', [0, '1 000', 'x', { shown: fr }])) as { replaced: { cells: number; left: number } }
    expect([res.replaced, await detail(o, 'A1')]).toEqual([{ cells: 1, left: 0 }, ['string', 'a x']])
  })

  test('a General number too wide for its column gives up decimals with the locale sign', () => {
    const size = (s: string) => s.length * 7
    expect(fitNumber('1234,56789', 50, 50, size, true, 7, ',').text).toBe('1234,57')
    expect(fitNumber('123456789,5', 50, 50, size, true, 7, ',').text).toBe('1,2E+08')
  })

  test('the currency button: a currency the host names, as the locale writes it', () => {
    expect([currencyFormat('EUR', 'de-DE'), currencyFormat('VND', 'vi-VN'), currencyFormat('USD', 'en-US'), currencyFormat('EUR'), currencyFormat('nonsense', 'de-DE')]).toEqual(['#,##0.00 "€"', '#,##0 "₫"', '"$"#,##0.00', '"€"#,##0.00', undefined])
  })
})

describe('in a room', () => {
  const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
  async function settle(cs: Collab[]) {
    for (let i = 0; i < 300; i++) {
      await sleep(10)
      await Promise.all(cs.map((c) => c.session.idle()))
      if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }

  test('a date into a percent cell, a value and a replacement of one reader end alike on every copy', async () => {
    const file = await grid([[{ s: PERCENT }, { s: PERCENT }]])
    const hub = new CollabHub()
    const open = async (name: string) => {
      const client = await DocumentClient.open(file, { worker: false, name: 'a.xlsx' })
      await client.call('xlsx.load', 0)
      await sleep(20)
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'x', user: { name } }) }
    }
    const [a, b] = [await open('Ann'), await open('Bo')]
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.set', 0, [{ ...at('A1'), input: '25.12.2026' }, { ...at('B1'), input: '28.12.2026', value: 46384 }, { ...at('C1'), input: '1,5' }], { locale: 'de-DE' })
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.replace', 0, '1,5', '2,5', { shown: shownSigns('de-DE') })
    await settle([a.collab, b.collab])
    for (const { client } of [a, b]) {
      const block = await client.call('xlsx.block', 0, 0, 1)
      expect(block.rows[0].cells.map((c) => c[1])).toEqual(['25.12.2026', '4638400%', '2.5'])
    }
    a.collab.close()
    b.collab.close()
  })

  test('a list label typed on one copy travels as the value: the others need no signs', async () => {
    const styles = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="0.00 &quot;kg&quot;"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf numFmtId="164"/></cellXfs></styleSheet>`
    const list = '<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="C1:C4"><formula1>$A$1:$A$2</formula1></dataValidation></dataValidations>'
    const file = await book({ styles, sheets: [{ name: 'S', rows: rows([[{ s: 1, v: 1.5 }], [{ s: 1, v: 1234.5 }]]), tail: list }] })
    const hub = new CollabHub()
    const open = async (name: string) => {
      const client = await DocumentClient.open(file, { worker: false, name: 'a.xlsx' })
      await client.call('xlsx.load', 0)
      await sleep(20)
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'x', user: { name } }) }
    }
    const [a, b] = [await open('Ann'), await open('Bo')]
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.set', 0, [{ ...at('C1'), input: '1,50 kg' }], { locale: 'de-DE', validate: true })
    await settle([a.collab, b.collab])
    for (const { client } of [a, b]) {
      const block = await client.call('xlsx.block', 0, 0, 1)
      expect(block.rows[0].cells.find((c) => c[0] === 2)?.[1]).toBe('1.5')
    }
    a.collab.close()
    b.collab.close()
  })
})

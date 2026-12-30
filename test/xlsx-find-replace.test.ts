/** Find and Replace look at what a cell shows and what its editor has: dates, percentages, grouped numbers, wildcards (#356) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { comparable, searcher } from '../src/core/find'
import { DocumentClient } from '../src/core/worker/client'
import { formatValue, readAsShown } from '../src/core/xlsx/numfmt'
import { shownSigns } from '../src/core/xlsx/typed-date'
import { book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

const FORMATS = ['General', 'yyyy-mm-dd', '0%', '#,##0', 'd mmm yyyy', '0.0', 'h:mm', 'dd/mm/yyyy hh:mm', '[h]:mm', '"$"#,##0.00', 'm/d/yyyy']
const esc = (t: string) => t.replace(/"/g, '&quot;')
const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts>' + FORMATS.map((f, i) => (i ? `<numFmt numFmtId="${200 + i}" formatCode="${esc(f)}"/>` : '')).join('') + '</numFmts>' +
  '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>' +
  `<cellXfs>${FORMATS.map((_, i) => `<xf numFmtId="${i ? 200 + i : 0}" applyNumberFormat="1"/>`).join('')}<xf numFmtId="14" applyNumberFormat="1"/></cellXfs></styleSheet>`
const DATE = 46000
const n = (v: number, fmt: string): CellSpec => ({ v, s: FORMATS.indexOf(fmt) })
const open = async (cells: CellSpec[]) => openBook(await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows(cells.map((c) => [c])) }] }))
const find = async (o: Opened, q: string, opts: object = {}) => ((await o.engine.call('xlsx.find', [0, q, opts])) as { r: number }[]).map((m) => m.r + 1).join(' ')
const replace = async (o: Opened, q: string, by: string, opts: object = {}) => ((await o.engine.call('xlsx.replace', [0, q, by, opts])) as { replaced: { cells: number; left: number } } | null)?.replaced ?? null
const raw = async (o: Opened, r: number) => ((await o.engine.call('xlsx.cell', [0, r - 1, 0])) as { value: string } | undefined)?.value ?? ''

describe('the table of the issue', () => {
  const cells = [n(1234, '#,##0'), n(DATE, 'yyyy-mm-dd'), n(0.5, '0%'), 'a*b', 'axxb', 'what?']
  test('find', async () => {
    const o = await open(cells)
    for (const [q, at] of [['1234', '1'], ['1,234', '1'], ['2025', '2'], ['50', '3'], ['a*b', '4 5'], ['?', '1 2 3 4 5 6'], ['a~*b', '4'], ['what~?', '6'], ['a?*b', '4 5'], ['a??b', '5']]) expect([q, await find(o, q)]).toEqual([q, at])
    expect(await find(o, 'a*', { whole: true })).toBe('4 5')
    expect(await find(o, 'x*', { whole: true })).toBe('')
    expect(await find(o, 'A*B', { matchCase: true })).toBe('')
  })
  test('replace', async () => {
    const o = await open(cells)
    expect(await replace(o, '2025', '2030')).toEqual({ cells: 1, left: 0 })
    expect([await o.shown(0, 1, 0), (await o.engine.call('xlsx.cell', [0, 1, 0]) as { type: string }).type]).toEqual(['2030-12-09', 'number'])
    await replace(o, '50', '60')
    expect([await o.shown(0, 2, 0), await raw(o, 3)]).toEqual(['60%', '0.6'])
    expect(await replace(o, 'a~*b', 'star')).toEqual({ cells: 1, left: 0 })
    expect([await raw(o, 4), await raw(o, 5)]).toEqual(['star', 'axxb'])
    await o.engine.call('xlsx.undo', [] as never)
    await o.engine.call('xlsx.undo', [] as never)
    await o.engine.call('xlsx.undo', [] as never)
    expect(await Promise.all([1, 2, 3, 4].map((r) => raw(o, r)))).toEqual(['1234', '46000', '0.5', 'a*b'])
  })
  test('a date from which something is taken that makes it none stays as it is', async () => {
    const o = await open([...cells, n(DATE, 'd mmm yyyy')])
    expect(await replace(o, '0', '')).toEqual({ cells: 1, left: 2 })
    expect([await o.shown(0, 1, 0), await raw(o, 2), await o.shown(0, 2, 0), await o.shown(0, 6, 0)]).toEqual(['2025-12-09', '46000', '5%', '9 Dec 2025'])
  })
})

describe('dates', () => {
  test('are replaced in as they are shown, and keep what is not shown', async () => {
    const o = await open([n(DATE + 0.4, 'd mmm yyyy'), n(DATE + 0.4, 'h:mm'), n(DATE + 0.25, 'dd/mm/yyyy hh:mm'), n(1.25, '[h]:mm')])
    await replace(o, 'Dec', 'Nov')
    expect([await o.shown(0, 0, 0), Number(await raw(o, 1))]).toEqual(['9 Nov 2025', DATE - 30 + 0.4])
    await replace(o, '9:36', '10:00')
    expect([await o.shown(0, 1, 0), Math.floor(Number(await raw(o, 2)))]).toEqual(['10:00', DATE])
    await replace(o, '09/12/2025', '10/12/2026')
    expect(await o.shown(0, 2, 0)).toBe('10/12/2026 06:00')
    expect(await replace(o, '30', '31')).toEqual(null)
    expect(await raw(o, 4)).toBe('1.25')
  })
  test('with fewer digits or letters than the format writes, a cell stays', async () => {
    const DAY = 43835 // 2020-01-05
    const table: [string, number, string, string, string | null][] = [
      // what the maintainer found
      ['d-mmm-yy', DATE, '25', '30', '9-Dec-30'],
      ['yyyy-mm-dd', DAY, '0', '', null],
      ['yyyymmdd', DATE, '12', '1', null],
      // a year
      ['yyyy', DATE, '2025', '30', null],
      ['yyyy', DATE, '2025', '2030', '2030'],
      ['yyyy', DATE, '20', '', null],
      ['yy', DATE, '25', '5', null],
      ['yy', DATE, '25', '2030', null],
      ['d/m/yy', DATE, '9/12/25', '9/12/2030', null],
      // the day, the month, the time in two digits
      ['dd/mm/yyyy', DATE, '09', '9', null],
      ['dd/mm/yyyy', DATE, '/12/', '/1/', null],
      ['dd', DATE, '09', '9', null],
      ['hh:mm:ss', 0.4, '09', '9', null],
      ['hh:mm:ss', 0.4, '36', '6', null],
      ['h:mm', 0.4, '36', '3', null],
      ['h:mm', 0.4, '9', '10', '10:36'],
      // in one or two: a zero in front says the same
      ['d/m/yyyy', DATE, '9/12', '08/01', '8/1/2025'],
      ['h:mm', 0.4, '9:36', '08:15', '8:15'],
      // one that would be none
      ['h:mm', 0.4, '9:36', '25:00', null],
      ['dd/mm/yyyy', DATE, '09/12/2025', '31/02/2026', null],
      ['m/d/yyyy', DATE, '12/', '13/', null],
      // digits with nothing between them can be parted in two ways
      ['dmyyyy', DATE, '9', '1', null],
      ['yyyymmdd', DATE, '1209', '0112', '20250112'],
      // names
      ['d mmmm yyyy', DATE, 'ember', '', null],
      ['d mmm yyyy', DATE, 'Dec', 'December', '9 Dec 2025'],
      ['d mmm yyyy', DATE, 'Dec', 'November', '9 Nov 2025'],
      ['d mmm yyyy', DATE, 'Dec', 'De', null],
      ['ddd, d mmm yyyy', DATE, '2025', '2030', 'Mon, 9 Dec 2030'],
      ['ddd, d mmm yyyy', DATE, 'Tue', 'Mon', null],
      ['dddd', DATE, 'Tues', 'Wednes', null],
      // the half of the day
      ['h:mm AM/PM', 0.4, 'AM', 'PM', '9:36 PM'],
      ['h:mm AM/PM', 0.4, 'AM', 'P', null],
      ['h:mm AM/PM', 0.4, '9:36', '13:36', null],
      ['h:mm AM/PM', 0.4, '9:36 AM', '13:36 PM', null],
      ['h:mm A/P', 0.4, 'A', 'P', '9:36 P'],
      // a year written twice, one of them changed; a month as a name and a number
      ['yyyy, d.m.yyyy', DATE, '2025,', '2030,', null],
      ['yyyy, d.m.yyyy', DATE, '2025', '2030', '2030, 9.12.2030'],
      ['mmm (m)', DATE, 'Dec', 'Nov', null],
      // hours counted on
      ['[h]:mm', 1.5, '36:00', '40:00', null],
      ['[h]:mm', 1.5, '36', '40', null],
      ['[mm]:ss', 0.01, '14:24', '15:00', null],
      ['mm:ss.0', 0.01, '14:24.0', '15:00.0', null],
      // a whole date by a number; a word is what is typed
      ['d mmm yyyy', DATE, '9 Dec 2025', '5', null],
      ['d mmm yyyy', DATE, '9 Dec 2025', 'later', 'later'],
      ['[h]:mm', 1.5, '36:00', 'later', 'later'],
    ]
    for (const [fmt, v, q, by, to] of table) for (const whole of [false, true]) {
      const o = await openBook(await book({ styles: STYLES.replace('d mmm yyyy', fmt), sheets: [{ name: 'S', rows: rows([[{ v, s: FORMATS.indexOf('d mmm yyyy') }]]) }] }))
      const was = await o.shown(0, 0, 0)
      if (whole && was !== q) continue
      const at = [fmt, q, by, whole]
      const left = await replace(o, q, by, { whole })
      if (to === null) expect([...at, left, await raw(o, 1), await o.shown(0, 0, 0)]).toEqual([...at, null, String(v), was])
      else expect([...at, await o.shown(0, 0, 0)]).toEqual([...at, to])
    }
  })
  test('formats and replacements at random: what is written reads as it is shown, or nothing is', () => {
    let seed = 11
    const rnd = (k: number) => (seed = (seed * 1664525 + 1013904223) % 4294967296) % k
    const pick = <T,>(l: readonly T[]) => l[rnd(l.length)]
    const parts = ['yyyy', 'yy', 'm', 'mm', 'mmm', 'mmmm', 'd', 'dd', 'ddd', 'dddd', 'h', 'hh', 's', 'ss', 'AM/PM', 'A/P']
    let read = 0
    for (let i = 0; i < 40_000; i++) {
      const fmt = pick(['', '', '[$-407]', '[$-42A]', '[$-411]']) + Array.from({ length: 1 + rnd(5) }, () => pick(parts)).join(pick(['-', '/', ' ', ', ', ':', '', '" 1"']))
      const v = pick([0, 1, 59, 61]) * rnd(2) || rnd(80_000) + pick([0, 0, 0.4, 0.99, 0.5])
      const date1904 = !rnd(4)
      const text = formatValue(v, fmt, date1904).text
      const from = rnd(text.length)
      const by = pick(['', '1', '0', '12', '30', '2030', text.slice(rnd(text.length)), 'Nov', 'P', 'Mon'])
      const next = text.slice(0, from) + by + text.slice(from + 1 + rnd(4))
      const got = readAsShown(next, v, fmt, date1904)
      if (got === undefined) continue
      read++
      // (a zero in front, a name in full and another case say the same; the weekday goes with the day)
      const plain = (t: string) => t.toLowerCase().replace(/\p{L}+\.?/gu, (x) => x.slice(0, 1)).replace(/(?<!\d)0(?=\d)/g, '').replace(/\s+/g, ' ').trim()
      const then = formatValue(got, fmt, date1904).text
      if (!/ddd|"/.test(fmt)) expect([fmt, v, next, date1904, plain(then)]).toEqual([fmt, v, next, date1904, plain(next)])
      if (got !== v && /yy/.test(fmt)) expect(got).toBeGreaterThanOrEqual(0)
    }
    expect(read).toBeGreaterThan(1000)
  })
  test('found as they are edited too: the short date of the reader; what is written for all of one is read so', async () => {
    const us = shownSigns('en-US')
    const o = await open([n(DATE, 'd mmm yyyy'), { v: DATE, s: FORMATS.length }, n(DATE, 'm/d/yyyy')])
    expect(await find(o, '12/9/2025', { shown: us })).toBe('1 2 3')
    expect(await find(o, '2025-12-09')).toBe('1 2 3')
    await replace(o, '12/9/2025', '1/2/2026', { shown: us })
    expect(await Promise.all([1, 2, 3].map((r) => raw(o, r)))).toEqual(['46024', '46024', '46024'])
    expect(await o.shown(0, 0, 0)).toBe('2 Jan 2026')
    await replace(o, '2 Jan 2026', 'none')
    expect(await raw(o, 1)).toBe('none')
  })
  test('a day no month has is refused', async () => {
    const o = await open([n(46053, 'yyyy-mm-dd')])
    expect(await o.shown(0, 0, 0)).toBe('2026-01-31')
    expect(await replace(o, '-01-', '-02-')).toBeNull()
    expect(await raw(o, 1)).toBe('46053')
  })
  test('what a format shows is read back as the same number, whatever the format', () => {
    const formats = ['yyyy-mm-dd', 'd/m/yy', 'mmm d, yyyy', 'dddd, d mmmm yyyy', 'yyyy"年"m"月"d"日"', '[$-407]d. mmmm yyyy', '[$-42A]d mmmm yyyy', 'h:mm AM/PM', 'hh:mm:ss', 'd mmm h:mm', 'm:ss', 'yyyy', 'mmm-yy', 'ddd', '\\(d\\)']
    for (const f of formats) for (const v of [61, 367.5, 46000, 46022.999, 46000.123456, 73050.75]) expect([f, v, readAsShown(formatValue(v, f).text, v, f)]).toEqual([f, v, v === 46022.999 || v === 46000.123456 ? expect.closeTo(v, 4) : v])
    for (const f of ['[h]:mm', 'ss.00', 'mmmmm', '0.00', '[$-411]ge.m.d']) expect(readAsShown(formatValue(46000.5, f).text, 46000.5, f)).toBeUndefined()
    expect(readAsShown('Dec-26', 46000, 'mmm-yy')).toBe(46365)
    expect(readAsShown('9:30 PM', 46000.4, 'h:mm AM/PM')).toBe(46000 + 21.5 / 24)
    expect(readAsShown('13:30 PM', 46000.4, 'h:mm AM/PM')).toBeUndefined()
    expect(readAsShown('2025-12-09', 46000 - 1462, 'yyyy-mm-dd', true)).toBe(44538)
    expect(readAsShown('2026-12-09', 46000 - 1462, 'yyyy-mm-dd', true)).toBe(44903)
  })
})

describe('numbers', () => {
  test('are found with all their digits, and replaced in as shown only where nothing is rounded', async () => {
    const o = await open([n(1234.5678, '0.0'), n(1234567, '#,##0'), n(1234.5, '"$"#,##0.00'), 0.1234])
    expect(await find(o, '5678')).toBe('1')
    expect(await find(o, '1234')).toBe('1 2 3 4')
    expect(await replace(o, '1,234,', '9,876,')).toEqual({ cells: 1, left: 0 })
    expect([await raw(o, 2), await o.shown(0, 1, 0)]).toEqual(['9876567', '9,876,567'])
    // (changed, though the cell looks as before)
    expect(await replace(o, '5678', '5679')).toEqual({ cells: 1, left: 0 })
    expect(await raw(o, 1)).toBe('1234.5679')
    // what is part of the format is left
    expect(await replace(o, '$', 'x')).toBeNull()
    expect(await raw(o, 3)).toBe('1234.5')
  })
  test('with a decimal comma', async () => {
    const de = shownSigns('de-DE')
    const o = await open([n(1234.5, '0.0'), n(1234567, '#,##0'), n(0.125, '0%')])
    expect(await find(o, '1234,5', { shown: de })).toBe('1')
    expect(await find(o, '1.234.567', { shown: de })).toBe('2')
    expect(await find(o, '12,5%', { shown: de })).toBe('3')
    await replace(o, '1.234.567', '7.654.321', { shown: de })
    await replace(o, '12,5', '13,5', { shown: de })
    expect([await raw(o, 2), await raw(o, 3)]).toEqual(['7654321', '0.135'])
  })
})

describe('wildcards', () => {
  const all = (text: string, q: string, matchCase?: boolean) => searcher(q, matchCase).all(text).map(([a, b]) => text.slice(a, b))
  test('the places', () => {
    expect(all('x (a) y (b) z', '(*)')).toEqual(['(a) y (b)'])
    expect(all('one, two, three', ',*')).toEqual([', two, three'])
    expect(all('one, two, three', '*,')).toEqual(['one, two,'])
    expect(all('abcabc', 'a?c')).toEqual(['abc', 'abc'])
    expect(all('abc', '*')).toEqual(['abc'])
    expect(all('', '*')).toEqual([])
    expect(all('ab', '?')).toEqual(['a', 'b'])
    expect(all('👍b', '?b')).toEqual(['👍b'])
    expect(all('a~b ~~', '~~')).toEqual(['~', '~', '~'])
    expect(all('a~b', '~b')).toEqual(['~b'])
    expect(all('Vie\u0323\u0302t Viet', 'Vi\u1ec7?')).toEqual(['Vie\u0323\u0302t'])
    expect(all('AbC', 'a*c', true)).toEqual([])
  })
  test('the same as a regular expression, on 20,000 texts and patterns', () => {
    let seed = 3
    const rnd = (k: number) => (seed = (seed * 1664525 + 1013904223) % 4294967296) % k
    const word = (chars: string, k: number) => Array.from({ length: rnd(k) }, () => chars[rnd(chars.length)]).join('')
    for (let i = 0; i < 20_000; i++) {
      const [t, q] = [word('abc', 9), word('abc*?', 6)]
      if (!q) continue
      const src = [...q].map((c) => (c === '*' ? '[^]*' : c === '?' ? '[^]' : c)).join('')
      const s = searcher(q)
      expect([t, q, s.has(t, true)]).toEqual([t, q, !!t && new RegExp(`^${src}$`).test(t)])
      expect([t, q, s.has(t)]).toEqual([t, q, !!t && new RegExp(src).test(t)])
      expect([t, q, ...s.all(t).map(([a, b]) => t.slice(a, b))]).toEqual([t, q, ...[...t.matchAll(new RegExp(src, 'g'))].map((m) => m[0]).filter((x) => x)])
    }
  })
  test('a pattern of many stars is not slow on a long text', () => {
    const text = comparable('a'.repeat(32_000))
    const t = performance.now()
    expect(searcher('a*'.repeat(100) + 'b').has(text)).toBe(false)
    expect(searcher('*a'.repeat(100) + '?b').has(text, true)).toBe(false)
    expect(performance.now() - t).toBeLessThan(1000)
  })
  test('in formulas; the text put in has none', async () => {
    const o = await open([{ f: 'SUM(B1:B9)', v: 0 }, { f: 'MAX(B1:B9)', v: 0 }, 'a-b'])
    expect(await find(o, 'sum(*9)', { formulas: true })).toBe('1')
    await replace(o, '(*)', '(C1)', { formulas: true })
    expect([await o.formula(0, 0, 0), await o.formula(0, 1, 0)]).toEqual(['=SUM(C1)', '=MAX(C1)'])
    await replace(o, 'a?b', '*~?')
    expect(await raw(o, 3)).toBe('*~?')
  })
})

test('in a shared room both copies have the same date, also undone, redone and saved', async () => {
  const hub = new CollabHub()
  const file = await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows([[n(DATE + 0.25, 'yyyy-mm-dd')], [n(DATE, 'd mmm yyyy')], [n(1234.5, '"$"#,##0.00')]]) }] })
  const join = async (name: string) => {
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    await new Promise((r) => setTimeout(r, 30))
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 5), room: 'dates', user: { name } }) }
  }
  const [a, b] = [await join('Ann'), await join('Bo')]
  const settle = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      await Promise.all([a.collab.session.idle(), b.collab.session.idle()])
      if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
    }
    throw new Error('did not settle')
  }
  const both = () => Promise.all([a, b].map(async ({ client }) => {
    const o = await openBook((await client.call('save')) as Blob)
    return Promise.all([1, 2, 3].map((r) => raw(o, r))).then((x) => x.join(' '))
  }))
  await settle()
  await Promise.all([a.client.call('xlsx.replace', 0, '2025', '2030'), b.client.call('xlsx.set', 0, [{ r: 5, c: 4, input: 'x' }])])
  await settle()
  expect(await both()).toEqual(['47826.25 47826 1234.5', '47826.25 47826 1234.5'])
  await a.client.call('xlsx.undo')
  await settle()
  expect(await both()).toEqual(['46000.25 46000 1234.5', '46000.25 46000 1234.5'])
  await a.client.call('xlsx.redo')
  await b.client.call('xlsx.replace', 0, '1234', '3234')
  await settle()
  expect(await both()).toEqual(['47826.25 47826 3234.5', '47826.25 47826 3234.5'])
  a.collab.close()
  b.collab.close()
})

test('a date in a row the filter hides is left and counted', async () => {
  const xml = rows([['When'], [n(DATE, 'yyyy-mm-dd')], [n(DATE, 'yyyy-mm-dd')]]).replace('<row r="2"', '<row r="2" hidden="1"')
  const o = await openBook(await book({ styles: STYLES, sheets: [{ name: 'S', rows: xml, tail: '<autoFilter ref="A1:A3"><filterColumn colId="0"><customFilters><customFilter operator="greaterThan" val="50000"/></customFilters></filterColumn></autoFilter>' }] }))
  expect(await replace(o, '2025', '2030')).toEqual({ cells: 1, left: 1 })
  expect([await raw(o, 2), await raw(o, 3)]).toEqual(['46000', '47826'])
})

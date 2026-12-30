/** a duration of 24 hours or more typed in a cell is a number that counts in a sum, in a format that counts its hours (#1279) */
import { expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { formatValue } from '../src/core/xlsx/numfmt'
import { dateEditText, readDateTime } from '../src/core/xlsx/typed-date'
import { book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

const YEAR = 2026
const LOCALES = [undefined, 'en-US', 'en-GB', 'de-DE', 'fr-FR', 'vi-VN', 'ar-EG', 'zh-CN']
const secs = (h: number, m = 0, s = 0) => (h * 3600 + m * 60 + s) / 86400
const FORMATS = ['[h]:mm', 'h:mm', '0.00', '@']
const styles =
  `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="${FORMATS.length}">${FORMATS.map((f, i) => `<numFmt numFmtId="${164 + i}" formatCode="${f}"/>`).join('')}</numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>` +
  `<cellXfs count="${FORMATS.length + 1}"><xf numFmtId="0"/>${FORMATS.map((_, i) => `<xf numFmtId="${164 + i}" applyNumberFormat="1"/>`).join('')}</cellXfs></styleSheet>`
const open = async (grid: (CellSpec | null)[][]) => openBook(await book({ sheets: [{ name: 'S', rows: rows(grid) }], styles }))
const type = (o: Opened, r: number, c: number, input: string, locale?: string) => o.engine.call('xlsx.set', [0, [{ r, c, input }], { year: YEAR, ...(locale ? { locale } : {}) }])
const cell = async (o: Opened, r: number, c = 0) => {
  const d = (await o.engine.call('xlsx.cell', [0, r, c])) as { type: string; value: string }
  return [d.type, d.type === 'number' ? Number(Number(d.value).toFixed(9)) : d.value, await o.shown(0, r, c)]
}
const near = (n: number) => Number(n.toFixed(9))

test('40:00, 38:30 and 8:00 add up to 86:30, in every locale, and in the file saved', async () => {
  for (const locale of LOCALES) {
    const o = await open([['Hours'], [null], [null], [null], [{ f: 'SUM(A2:A4)', s: 1 }]])
    for (const [i, t] of ['40:00', '38:30', '8:00'].entries()) await type(o, i + 1, 0, t, locale)
    const want = [['number', near(secs(40)), '40:00:00'], ['number', near(secs(38, 30)), '38:30:00'], ['number', near(secs(8)), '8:00'], ['number', near(secs(86, 30)), '86:30']]
    const got = async (b: Opened) => Promise.all([1, 2, 3, 4].map((r) => cell(b, r)))
    expect([locale, await got(o)]).toEqual([locale, want])
    expect([locale, await got(await openBook((await o.save()).blob))]).toEqual([locale, want])
  }
})

test('the first and the last duration, and what is none', () => {
  const read = (t: string) => readDateTime(t, { date1904: false, locale: 'en-US', year: YEAR })
  for (const [t, serial] of [['24:00', 1], ['24:00:01', secs(24, 0, 1)], ['99:59:59', secs(99, 59, 59)], ['100:00', secs(100)], ['9999:59:59', secs(9999, 59, 59)]] as const) expect([t, read(t)]).toEqual([t, { serial, fmt: '[h]:mm:ss' }])
  // (a time of the clock is what it was)
  expect(read('23:59:59')).toEqual({ serial: secs(23, 59, 59), fmt: 'h:mm:ss' })
  for (const t of ['10000:00', '040:00', '0040:00', '40:0', '40:60', '40:00:60', '40:00:5', '40:00 PM', '24:00 AM', '1/2/2025 24:00', '2025-01-02 40:00', '2025-01-02T40:00']) expect([t, read(t)]).toEqual([t, undefined])
  // (the fields of a text file, and an edit of an older version, are read as before)
  expect(readDateTime('40:00', { date1904: false, year: 0 })).toBeUndefined()
})

test('no cell shows it as a time of day: only a format that counts the hours stays, and a Text cell keeps the text', async () => {
  const o = await open([FORMATS.map((_, i) => ({ s: i + 1 }))])
  for (const c of FORMATS.keys()) await type(o, 0, c, '40:00')
  expect(await Promise.all([...FORMATS.keys()].map((c) => cell(o, 0, c)))).toEqual([['number', near(secs(40)), '40:00'], ['number', near(secs(40)), '40:00:00'], ['number', near(secs(40)), '40:00:00'], ['string', '40:00', '40:00']])
  // (typed over 8:00, which gave the cell its h:mm; a time of day typed there keeps that, as before)
  const p = await open([[null, { s: 2 }]])
  for (const t of ['8:00', '40:00']) await type(p, 0, 0, t)
  await type(p, 0, 1, '12:30')
  expect([await cell(p, 0, 0), await cell(p, 0, 1)]).toEqual([['number', near(secs(40)), '40:00:00'], ['number', near(secs(12, 30)), '12:30']])
  // (and pasted)
  await p.engine.call('xlsx.pasteTable', [0, { r: 0, c: 1 }, [[{ text: '38:30' }]], { locale: 'en-US' }])
  expect(await cell(p, 0, 1)).toEqual(['number', near(secs(38, 30)), '38:30:00'])
})

test('edited again it starts as what reads back as the same duration', () => {
  const text = (serial: number, fmt: string, locale?: string) => dateEditText(serial, fmt, formatValue(serial, fmt, false).text, { date1904: false, locale, year: YEAR })
  // (16:00 of a cell that shows 40 hours so, 90:30 for minutes and seconds, seconds that are not shown)
  expect([text(secs(40), 'h:mm'), text(secs(40), 'h:mm AM/PM'), text(secs(1, 30, 30), '[mm]:ss'), text(secs(0, 12, 30), '[mm]:ss'), text(secs(40, 0, 30), '[h]:mm'), text(secs(36), '[h]')]).toEqual(['40:00:00', '40:00:00', '1:30:30', '0:12:30', '40:00:30', '36:00:00'])
  // (the d of a color is no day)
  expect([text(secs(57, 47, 41), 'hh:mm:ss;[Red]-hh:mm:ss'), text(secs(40), '[Red]h:mm')]).toEqual(['57:47:41', '40:00:00'])
  // (a day of January 1900 is not one, nor what no one can type)
  expect([text(5, 'd/m/yyyy', 'en-GB'), text(secs(10000), '[h]:mm', 'en-GB')]).toEqual([undefined, undefined])
  let seed = 1279
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  const formats = ['h:mm', 'h:mm:ss', 'h:mm AM/PM', '[h]:mm', '[h]:mm:ss', '[mm]:ss', '[ss]', 'mm:ss', '"in all "[h]:mm', 'h:mm;[Red]-h:mm', '[White]h:mm:ss']
  let wrong = 0
  for (let i = 0; i < 4000; i++) {
    // (up to the end of February 1900, where a time with its day begins to be a date)
    const total = rnd(2) ? rnd(86400) : rnd(59 * 86400)
    const fmt = formats[rnd(formats.length)]
    const locale = LOCALES[rnd(LOCALES.length)]
    const shown = formatValue(total / 86400, fmt, false).text
    const back = readDateTime(dateEditText(total / 86400, fmt, shown, { date1904: false, locale, year: YEAR }) ?? shown, { date1904: false, locale, year: YEAR })
    if (Math.round((back?.serial ?? NaN) * 86400) !== total) wrong++
  }
  expect(wrong).toBe(0)
})

test('one duration filled down goes on by an hour, as a time of day does; two go on at their step', async () => {
  const o = await open([[null, null, null, { s: 1, v: 1.5 }], [null, null, null]])
  await type(o, 0, 0, '40:00')
  await type(o, 0, 1, '23:00')
  await type(o, 0, 2, '30:00')
  await type(o, 1, 2, '37:30')
  const fill = (c0: number, c1: number, r1: number) => o.engine.call('xlsx.sheetOp', [0, { op: 'fill', range: { r0: 0, c0, r1: 3, c1 }, dir: 'down', mode: 'auto', src: { r0: 0, c0, r1, c1 } }])
  await fill(0, 1, 0)
  await fill(2, 2, 1)
  await fill(3, 3, 0)
  expect(await Promise.all([[2, 0], [3, 0], [3, 1], [2, 2], [3, 2], [3, 3]].map(async ([r, c]) => (await cell(o, r, c))[2]))).toEqual(['42:00:00', '43:00:00', '2:00', '45:00:00', '52:30:00', '39:00'])
})

test('in a room every copy has the same number and format, and Undo takes it back in each', async () => {
  const bytes = await (await book({ sheets: [{ name: 'S', rows: rows([['Hours'], [null], [null], [{ s: 2 }], [{ f: 'SUM(A2:A4)' }]]) }], styles })).arrayBuffer()
  const hub = new CollabHub()
  const peers = await Promise.all(
    ['Ann', 'Bob'].map(async (name) => {
      const client = await DocumentClient.open(new Blob([bytes]), { worker: false })
      await client.call('xlsx.load', 0)
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'x', user: { name } }) }
    }),
  )
  const settle = async () => {
    for (let i = 0; i < 300; i++) {
      await Bun.sleep(10)
      await Promise.all(peers.map((p) => p.collab.session.idle()))
      if (peers.every((p) => p.collab.pending === 0 && p.collab.status === 'live') && new Set(peers.map((p) => p.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  const shown = async () => Promise.all(peers.map((p) => p.client.call('xlsx.block', 0, 1, 4).then((b) => JSON.stringify(b).match(/\d+:\d\d(?::\d\d)?/g))))
  const values = async () => Promise.all(peers.map(async (p) => Promise.all([1, 2, 4].map(async (r) => Number(((await p.client.call('xlsx.cell', 0, r, 0)) as { value: string } | undefined)?.value ?? NaN).toFixed(6)))))
  await settle()
  await Promise.all([peers[0].client.call('xlsx.set', 0, [{ r: 1, c: 0, input: '40:00' }], { locale: 'en-US' }), peers[1].client.call('xlsx.set', 0, [{ r: 2, c: 0, input: '38:30' }], { locale: 'de-DE' })])
  await settle()
  const both = [secs(40).toFixed(6), secs(38, 30).toFixed(6), secs(78, 30).toFixed(6)]
  expect(await values()).toEqual([both, both])
  expect(await shown()).toEqual([['40:00:00', '38:30:00'], ['40:00:00', '38:30:00']])
  // (in a cell that shows times of day, too)
  await peers[1].client.call('xlsx.set', 0, [{ r: 3, c: 0, input: '30:00' }], { locale: 'de-DE' })
  await settle()
  expect(await shown()).toEqual([['40:00:00', '38:30:00', '30:00:00'], ['40:00:00', '38:30:00', '30:00:00']])
  await peers[1].client.call('xlsx.undo')
  await settle()
  await peers[0].client.call('xlsx.undo')
  await settle()
  expect((await values()).map((v) => v[2])).toEqual([both[1], both[1]])
})

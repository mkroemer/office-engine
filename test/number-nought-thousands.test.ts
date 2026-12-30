/** "0.250" where the point groups thousands is no number: no one writes 250 so (#1281) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { numberSyntax, parseNumber, readTyped } from '../src/core/number-input'
import { DocumentClient } from '../src/core/worker/client'
import { replacedNumber } from '../src/core/xlsx/numfmt'
import { book, openBook, rows, type Opened } from './xlsx-builder'

const value = (t: string, locale?: string) => readTyped(t, locale)?.value ?? null
const open = async (grid: Parameters<typeof rows>[0]) => openBook(await book({ sheets: [{ name: 'S', rows: rows(grid) }] }))
const type = (o: Opened, r: number, c: number, input: string, locale?: string) => o.engine.call('xlsx.set', [0, [{ r, c, input }], locale ? { locale } : {}])
const cell = async (o: Opened, r: number, c = 0) => {
  const d = (await o.engine.call('xlsx.cell', [0, r, c])) as { type: string; value: string }
  return d.type === 'number' ? Number(d.value) : d.value
}

describe('a first group of nought', () => {
  test('is none, in every form an amount has, where the sign could be the decimal one of another locale', () => {
    for (const t of ['0.250', '0.500', '0.001', '-0.250', '+0.250', '00.250', '0.250 €', '€0.250', '0.250 ₫']) for (const locale of ['vi-VN', 'de-DE', 'es-ES', 'pt-BR', 'id-ID', 'tr-TR']) expect([t, locale, value(t, locale)]).toEqual([t, locale, null])
    expect([value('0,250'), value('0,250', 'en-US'), value('$0,250', 'en-US'), value('0,250', 'en-IN'), value('0,250', 'ja-JP')]).toEqual(Array(5).fill(null))
  })

  test('is read as it was where the sign can be no decimal one: a space, an apostrophe, two signs, decimals after it', () => {
    for (const [t, locale, n] of [['0 250', 'fr-FR', 250], ['0\u202f250', 'fr-FR', 250], ["0'250", 'de-CH', 250], ['٠٬٢٥٠', 'ar-EG', 250], ['0.500.000', 'de-DE', 500000], ['0,25,000', 'en-IN', 25000], ['0.250,75', 'de-DE', 250.75]] as const) expect([t, locale, value(t, locale)]).toEqual([t, locale, n])
  })

  test('nought itself is 0 whichever sign is meant, and what is not grouped is read as it was', () => {
    for (const [t, locale, n] of [
      ['0.000', 'vi-VN', 0], ['0,000', 'en-US', 0], ['0.000,5', 'de-DE', 0.5],
      ['0,250', 'vi-VN', 0.25], ['0.250', undefined, 0.25], ['0.250', 'en-US', 0.25], ['0.250', 'de-CH', 0.25], ['0,250', 'fr-FR', 0.25],
      ['1.234', 'vi-VN', 1234], ['1,234', undefined, 1234], ['10.250', 'de-DE', 10250], ['1.000', 'de-DE', 1000], ['1.234,50 €', 'de-DE', 1234.5], ['1 234,5', 'fr-FR', 1234.5], ['12,34,567', 'en-IN', 1234567],
    ] as const) expect([t, locale, value(t, locale)]).toEqual([t, locale, n])
  })

  test('no number under 1 is read a thousand times larger, and every number a locale groups is read back', () => {
    let seed = 1281
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    const locales = ['en-US', 'vi-VN', 'de-DE', 'fr-FR', 'de-CH', 'en-IN', 'es-ES', 'sv-SE', 'pl-PL', 'ru-RU', 'ar-EG', 'pt-BR']
    const wrong: unknown[] = []
    let refused = 0
    for (let i = 0; i < 4000; i++) {
      const locale = locales[rnd(locales.length)]
      // (written with the signs of another locale, read with these)
      const small = (rnd(999) + 1) / 1000
      const text = new Intl.NumberFormat(locales[rnd(locales.length - 2)], { minimumFractionDigits: 3 }).format(small)
      const n = value(text, locale)
      if (n === null) refused++
      else if (n !== small) wrong.push([text, locale, n])
      const large = rnd(2) ? rnd(2_000_000_000) : rnd(200_000) / 100
      const shown = new Intl.NumberFormat(locale, { maximumFractionDigits: 2 }).format(large)
      if (value(shown, locale) !== large) wrong.push([shown, locale, value(shown, locale)])
    }
    expect(wrong).toEqual([])
    expect(refused).toBeGreaterThan(1000)
  })

  test('a field (a margin, a size) keeps the value it had', () => {
    expect([parseNumber('0.250', 'de-DE'), parseNumber('0,250', 'de-DE'), parseNumber('0,250'), numberSyntax('de-DE').group]).toEqual([null, 0.25, null, ['.']])
  })
})

test('typed and pasted with vi-VN, 0.250 stays the text typed, and a sum leaves it out', async () => {
  const o = await open([['kg'], [null], [null], [null], [{ f: 'SUM(A2:A4)' }]])
  for (const [i, t] of ['0.250', '0,500', '1,5'].entries()) await type(o, i + 1, 0, t, 'vi-VN')
  await o.engine.call('xlsx.pasteTable', [0, { r: 1, c: 1 }, [[{ text: '0.250' }, { text: '0.250', v: 0.25 }, { text: '1.250' }]], { locale: 'vi-VN' }])
  const all = async (b: Opened) => [...(await Promise.all([1, 2, 3, 4].map((r) => cell(b, r)))), ...(await Promise.all([1, 2, 3].map((c) => cell(b, 1, c))))]
  // (one that comes with its value is that value)
  const want = ['0.250', 0.5, 1.5, 2, '0.250', 0.25, 1250]
  expect(await all(o)).toEqual(want)
  expect(await all(await openBook((await o.save()).blob))).toEqual(want)
})

test('Replace reads what comes of it alike', async () => {
  const signs = { decimal: ',', group: '.' }
  expect(['0.250', '-0.250', '0.000', '1.250', '0,250', '0.250,5'].map((t) => replacedNumber(t, signs))).toEqual([null, null, '0000', '1250', '0.250', '0250.5'])
  const o = await open([[1250, 0.5]])
  await o.engine.call('xlsx.replace', [0, '1250', '0.250', { shown: signs, whole: true }])
  await o.engine.call('xlsx.replace', [0, '0,5', '0,250', { shown: signs, whole: true }])
  expect([await cell(o, 0, 0), await cell(o, 0, 1)]).toEqual(['0.250', 0.25])
})

test('in a room it is the same text for the one whose decimal sign is the point', async () => {
  const bytes = await (await book({ sheets: [{ name: 'S', rows: rows([['kg'], [null], [null], [{ f: 'SUM(A2:A3)' }]]) }] })).arrayBuffer()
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
      if (peers.every((p) => p.collab.pending === 0 && p.collab.status === 'live') && peers[0].collab.session.rev === peers[1].collab.session.rev) return
    }
    throw new Error('did not settle')
  }
  await settle()
  await Promise.all([peers[0].client.call('xlsx.set', 0, [{ r: 1, c: 0, input: '0.250' }], { locale: 'vi-VN' }), peers[1].client.call('xlsx.set', 0, [{ r: 2, c: 0, input: '0.250' }], { locale: 'en-US' })])
  await settle()
  for (const p of peers) expect(await Promise.all([1, 2, 3].map(async (r) => ((await p.client.call('xlsx.cell', 0, r, 0)) as { value: string }).value))).toEqual(['0.250', '0.25', '0.25'])
})

test('Find and Replace go on in a cell whose format writes 250 as 0,250', async () => {
  const styles =
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="0,000"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
    '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>'
  for (const shown of [undefined, { decimal: ',', group: '.' }]) {
    const sign = shown ? '.' : ','
    const o = await openBook(await book({ styles, sheets: [{ name: 'S', rows: rows([[{ s: 1, v: 250 }], [{ s: 1, v: 250 }]]) }] }))
    await o.engine.call('xlsx.replace', [0, `0${sign}2`, `1${sign}2`, { shown }])
    expect([await cell(o, 0), await cell(o, 1)]).toEqual([1250, 1250])
    await o.engine.call('xlsx.replace', [0, `1${sign}25`, `0${sign}26`, { shown }])
    expect([await cell(o, 0), await cell(o, 1)]).toEqual([260, 260])
  }
})

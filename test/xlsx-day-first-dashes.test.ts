/** 05-12-2026 typed where the day comes first is 5 December, as 05/12/2026 is, and a formula counts from that day (#1289) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { dateEditText, readDateTime } from '../src/core/xlsx/typed-date'
import { book, openBook, rows, type Opened } from './xlsx-builder'

/** 5 December 2026 */
const DAY = 46361
const read = (t: string, locale?: string, year = 2026) => readDateTime(t, { locale, year, date1904: false })
const blank = async () => openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]) }] }))
const set = (o: Opened, r: number, c: number, input: string, locale?: string, more: object = {}) => o.engine.call('xlsx.set', [0, [{ r, c, input }], { locale, year: 2026, ...more }] as never)
const cell = async (o: Opened, r: number, c = 0) => {
  const { type, value } = (await o.engine.call('xlsx.cell', [0, r, c])) as { type: string; value: string }
  return type === 'number' ? Number(value) : value
}

describe('a full date with dashes', () => {
  test('is read with the day first where the locale writes it first, and shown as its short date', () => {
    for (const [locale, fmt] of [['vi-VN', 'd/m/yyyy'], ['en-GB', 'dd/mm/yyyy'], ['fr-FR', 'dd/mm/yyyy'], ['de-DE', 'dd.mm.yyyy'], ['pl-PL', 'd.mm.yyyy'], ['nl-NL', 'dd-mm-yyyy'], [undefined, 'dd/mm/yyyy']] as const) {
      expect([locale, read('05-12-2026', locale)]).toEqual([locale, { serial: DAY, fmt }])
      expect([locale, read('5-12-2026 10:30', locale)?.serial]).toEqual([locale, DAY + 0.4375])
      expect([locale, read('31-02-2026', locale)]).toEqual([locale, undefined])
    }
  })

  test('is no date where the month or the year comes first, and none without a full year', () => {
    for (const locale of ['en-US', 'zh-CN', 'ja-JP', 'hu-HU']) expect([locale, read('05-12-2026', locale)]).toEqual([locale, undefined])
    for (const locale of [undefined, 'vi-VN', 'de-DE', 'fr-FR']) for (const t of ['5-12', '10-11-12', '12-2026', '12/2026', '5-12/2026', '5/12-2026', '05-12-2026-01', '05--12-2026', '555-1234']) expect([locale, t, read(t, locale)]).toEqual([locale, t, undefined])
    // (Dutch writes its dates so, short ones too)
    expect(read('5-12-26', 'nl-NL')?.serial).toBe(DAY)
  })

  test('is text as before in what is not typed now: a field of a file, a pick from a list, an older version', async () => {
    expect(read('05-12-2026', 'vi-VN', 0)).toBeUndefined()
    expect(read('05-12-2026', undefined, 0)).toBeUndefined()
    const o = await blank()
    await set(o, 1, 0, '05-12-2026', 'vi-VN', { year: 0 })
    expect(await cell(o, 1)).toBe('05-12-2026')
  })

  test('typed as in the report: the formula counts from 5 December, with dashes and with slashes, saved and read again', async () => {
    const o = await blank()
    for (const [r, t] of [[1, '05-12-2026'], [2, '05/12/2026']] as const) {
      await set(o, r, 0, t, 'vi-VN')
      await set(o, r, 1, `=A${r + 1}+7`, 'vi-VN')
    }
    const all = async (b: Opened) => [await cell(b, 1), await cell(b, 1, 1), await cell(b, 2), await cell(b, 2, 1)]
    expect(await all(o)).toEqual([DAY, DAY + 7, DAY, DAY + 7])
    expect(await all(await openBook((await o.save()).blob))).toEqual([DAY, DAY + 7, DAY, DAY + 7])
  })

  test('a text of a cell is read by formulas as it was: month first, whoever typed it (#609)', async () => {
    const o = await blank()
    await set(o, 1, 0, "'05-12-2026", 'vi-VN')
    await set(o, 1, 1, '=A2+7', 'vi-VN')
    expect([await cell(o, 1), await cell(o, 1, 1)]).toEqual(['05-12-2026', 46154 + 7])
  })

  test('a cell that shows its date with dashes is edited as a text that gives the same day', () => {
    for (const locale of [undefined, 'vi-VN', 'en-US', 'de-DE']) {
      for (const [fmt, shown] of [['dd-mm-yyyy', '05-12-2026'], ['mm-dd-yyyy', '12-05-2026']]) {
        const ctx = { locale, year: 2026, date1904: false }
        const text = dateEditText(DAY, fmt, shown, ctx) ?? shown
        expect([locale, fmt, readDateTime(text, ctx)?.serial]).toEqual([locale, fmt, DAY])
      }
    }
  })

  test('pasted text is read so too, and in a room every copy has the day the one that typed meant', async () => {
    const hub = new CollabHub()
    const bytes = await book({ sheets: [{ name: 'S', rows: rows([[1]]) }] })
    const peers = await Promise.all(
      ['Ann', 'Ben'].map(async (name) => {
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
    await Promise.all([
      peers[0].client.call('xlsx.pasteTable', 0, { r: 1, c: 0 }, [[{ text: '05-12-2026' }], [{ text: '25-12-2026' }]], { locale: 'vi-VN' }),
      peers[1].client.call('xlsx.set', 0, [{ r: 1, c: 1, input: '05-12-2026' }, { r: 2, c: 1, input: '=A2+7' }], { locale: 'en-US' }),
    ])
    await settle()
    const at = (c: DocumentClient) => Promise.all([[1, 0], [2, 0], [1, 1], [2, 1]].map(async ([r, k]) => ((await c.call('xlsx.cell', 0, r, k)) as { value: string }).value))
    for (const p of peers) expect(await at(p.client)).toEqual([String(DAY), '46381', '05-12-2026', String(DAY + 7)])
  })
})

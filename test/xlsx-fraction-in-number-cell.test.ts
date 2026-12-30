/** `1/2` typed into a cell that has a number format is a half, as `0 1/2` is; without a format it is a day (#1280) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { book, openBook, type Opened } from './xlsx-builder'

const FORMATS = ['# ?/?', '0.00', '0', '0%', '"$"#,##0.00', '@', 'd/m/yyyy', '"no digits"', '#" pcs"', '# ??/??', '[Red]0.0', '[h]:mm']
const S = Object.fromEntries(FORMATS.map((f, i) => [f, i + 1]))
const styles =
  `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="${FORMATS.length}">${FORMATS.map((f, i) => `<numFmt numFmtId="${164 + i}" formatCode="${f.replace(/"/g, '&quot;')}"/>`).join('')}</numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>` +
  `<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="${FORMATS.length + 1}"><xf numFmtId="0"/>${FORMATS.map((_, i) => `<xf numFmtId="${164 + i}" applyNumberFormat="1"/>`).join('')}</cellXfs></styleSheet>`
const sheet = (rows: string, tail = '') => book({ sheets: [{ name: 'S', rows, tail }], styles })
const cellXml = (r: string, s: number, v?: number | string) => `<c r="${r}" s="${s}"${typeof v === 'string' ? ' t="str"' : ''}>${v === undefined ? '' : `<v>${v}</v>`}</c>`
const all = (row: number) => `<row r="${row}">${FORMATS.map((_, i) => cellXml(String.fromCharCode(65 + i) + row, i + 1)).join('')}</row>`

const cell = async (o: { call: any }, r: number, c: number) => {
  const { type, value } = await o.call('xlsx.cell', 0, r, c)
  return type === 'number' ? Number(value) : value
}
const client = (o: Opened) => ({ call: (op: string, ...args: unknown[]) => o.engine.call(op as never, args as never) as Promise<any> })
const typed = async (o: Opened, format: string | undefined, input: string, opts: object = { locale: 'en-US', year: 2026 }) => {
  const c = format === undefined ? 20 : S[format] - 1
  await o.engine.call('xlsx.set', [0, [{ r: 0, c, input }], opts as never])
  return cell(client(o), 0, c)
}

describe('1/2 in a cell with a number format', () => {
  test('is a number in every format that writes digits, and the format stays', async () => {
    const o = await openBook(await sheet(all(1)))
    for (const f of ['# ?/?', '0.00', '0', '0%', '"$"#,##0.00', '#" pcs"', '# ??/??', '[Red]0.0']) {
      expect([f, await typed(o, f, '1/2')]).toEqual([f, 0.5])
      expect([f, await typed(o, f, '3/4')]).toEqual([f, 0.75])
      expect([f, await typed(o, f, '-3/2')]).toEqual([f, -1.5])
      expect([f, await typed(o, f, ' 10/16 ')]).toEqual([f, 0.625])
    }
    const { rows } = (await o.engine.call('xlsx.block', [0, 0, 1])) as any
    expect(rows[0].cells.slice(0, 5).map((c: any[]) => c[1].trim())).toEqual(['5/8', '0.63', '1', '63%', '$0.63'])
  })

  test('the same in every locale, whatever the order of its dates', async () => {
    const o = await openBook(await sheet(all(1)))
    for (const locale of [undefined, 'en-US', 'en-GB', 'vi-VN', 'de-DE', 'fr-FR', 'zh-CN']) for (const t of ['1/2', '3/4', '12/31', '31/12']) expect([locale, t, await typed(o, '0.00', t, { locale })]).toEqual([locale, t, Number(t.split('/')[0]) / Number(t.split('/')[1])])
  })

  test('stays what it was in a cell without a format, one of dates or times, one of text and one that writes no digits', async () => {
    const o = await openBook(await sheet(all(1)))
    expect(await typed(o, undefined, '1/2')).toBe(46024)
    expect(await typed(o, 'd/m/yyyy', '1/2')).toBe(46024)
    expect(await typed(o, '[h]:mm', '1/2')).toBe(46024)
    expect(await typed(o, '@', '1/2')).toBe('1/2')
    expect(await typed(o, '"no digits"', '1/2')).toBe('1/2')
  })

  test('what is a date, or no fraction, is none in such a cell', async () => {
    const o = await openBook(await sheet(all(1)))
    for (const t of ['01/02', '1/02', '12/2026', '1/0', '1/32768', '1/2/3/4', '1 / 2', '1/2 cup', "'1/2", '3-4']) expect(await typed(o, '# ?/?', t)).toBe(t.replace(/^'/, ''))
    expect(await typed(o, '# ?/?', '1/2/2025')).toBe(45659)
  })

  test('a field of a file, a pick from a list and an edit of an older version (year 0) are as before', async () => {
    const o = await openBook(await sheet(all(1)))
    expect(await typed(o, '# ?/?', '1/2', { year: 0 })).toBe('1/2')
    expect(await typed(o, '0.00', '1/2', { year: 0 })).toBe('1/2')
  })

  test('pasted as text, from a table too; a text of the source stays text', async () => {
    const o = await openBook(await sheet(all(1)))
    await o.engine.call('xlsx.pasteTable', [0, { r: 0, c: 0 }, [[{ text: '1/2' }, { text: '3/4' }, { text: '1/2', v: '1/2' }]], { locale: 'en-US' }] as never)
    expect([await cell(client(o), 0, 0), await cell(client(o), 0, 1), await cell(client(o), 0, 2)]).toEqual([0.5, 0.75, '1/2'])
  })

  test('the text of a list wins over the fraction, and a listed half can be typed', async () => {
    const list = (ref: string, of: string) => `<dataValidation type="list" showErrorMessage="1" sqref="${ref}"><formula1>${of}</formula1></dataValidation>`
    const o = await openBook(await sheet(`<row r="1">${cellXml('A1', 1)}${cellXml('B1', 1)}${cellXml('C1', 0, '1/2')}${cellXml('D1', 1, 0.5)}</row>`, `<dataValidations count="2">${list('A1', '$C$1')}${list('B1', '$D$1')}</dataValidations>`))
    const put = (c: number, input: string) => o.engine.call('xlsx.set', [0, [{ r: 0, c, input }], { locale: 'en-US', validate: true }] as never)
    await put(0, '1/2')
    await put(1, '1/2')
    expect([await cell(client(o), 0, 0), await cell(client(o), 0, 1)]).toEqual(['1/2', 0.5])
    await expect(put(1, '3/4')).rejects.toThrow()
  })

  test('in a room both copies have what the one that typed read', async () => {
    const [hub, bytes] = [new CollabHub(), await sheet(all(1))]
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
    await Promise.all([peers[0].client.call('xlsx.set', 0, [{ r: 0, c: 0, input: '1/2' }], { locale: 'en-US' }), peers[1].client.call('xlsx.set', 0, [{ r: 0, c: 1, input: '3/4' }], { locale: 'vi-VN' })])
    await settle()
    for (const p of peers) expect([await cell(p.client, 0, 0), await cell(p.client, 0, 1)]).toEqual([0.5, 0.75])
  })
})

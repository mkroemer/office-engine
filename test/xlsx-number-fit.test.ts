import { describe, expect, test } from 'bun:test'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font/book'
import { Engine } from '../src/core/worker/engine'
import { workbookPages } from '../src/core/xlsx/draw'
import { fitNumber, isGeneral, numberRoom } from '../src/core/xlsx/fit'
import { fitCell } from '../src/react/xlsx/fit'
import { Axis } from '../src/react/xlsx/axis'
import { sheetPrintable } from '../src/react/xlsx/print'
import { en } from '../src/react/strings/en'
import type { DocumentClient } from '../src/core/worker/client'
import type { WorkbookMeta } from '../src/core/xlsx/types'
import { renderToStaticMarkup } from 'react-dom/server'
import { calibri, NUMBERS, numberBook } from './number-fit-book'

/** the texts of the first page of the book, with how many times as wide as high each is drawn */
async function printed(font: Uint8Array<ArrayBuffer>) {
  const engine = new Engine(() => {})
  await engine.open(await numberBook(), { name: 'n.xlsx' })
  const wb = (engine as unknown as { xlsx: Parameters<typeof workbookPages>[0] }).xlsx
  const { pages } = await workbookPages(wb, [0], { fonts: new FontBook([{ family: 'Calibri', src: font }]), part: async () => null, date: new Date(0), file: 'n.xlsx' })
  const out: { text: string; wide: number }[] = []
  const walk = (items: DrawItem[], wide: number) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items, it.transform ? wide * (Math.hypot(it.transform[0], it.transform[1]) / Math.hypot(it.transform[2], it.transform[3])) : wide)
      else if (it.t === 'text') out.push({ text: it.text, wide })
    }
  }
  walk(pages[0].items, 1)
  return out
}

describe('a number in a cell', () => {
  test('the PDF shows what the width was made for whole, and ### only where a number does not fit', async () => {
    const texts = (await printed(calibri())).map((t) => t.text)
    for (const [i, n] of NUMBERS.entries()) {
      const same = NUMBERS.filter((x) => x.shown === n.shown).length
      if (NUMBERS.findIndex((x) => x.shown === n.shown) === i) expect([n.shown, texts.filter((t) => t === n.shown).length]).toEqual([n.shown, same])
    }
  })

  test('with a font wider than the one the widths were made for the number is drawn narrower, not replaced', async () => {
    const texts = await printed(calibri(1.25))
    for (const n of NUMBERS.filter((x) => x.at[0] === 'A')) {
      const [first] = texts.filter((t) => t.text === n.shown)
      expect([n.shown, first?.wide > 0.78 && first?.wide < 0.95]).toEqual([n.shown, true])
    }
    // (and what does not fit is not saved by it)
    expect(texts.filter((t) => /^#+$/.test(t.text)).length).toBe(8)
    expect(texts.map((t) => t.text)).toContain('12.3')
  })

  test('the format says whether digits may be left out, not the look of the text', () => {
    const size = (s: string) => s.length * 7
    expect(fitNumber('12.50', 30, 31, size, false).text).toBe('####')
    expect(fitNumber('12.50', 30, 31, size, true).text).toBe('12.5')
    expect(fitNumber('12345678', 30, 31, size, false).text).toBe('####')
    expect(fitNumber('12345678', 35, 36, size, true).text).toBe('1E+07')
    for (const f of [undefined, '', 'General', 'general', '@', 'General;-General', 'General;;', '[Red]General;[Blue]-General', 'General "kg"']) expect([f, isGeneral(f)]).toEqual([f, true])
    for (const f of ['0', '0.00', '#,##0', '0.00E+00', 'dd/mm/yyyy', '"General"0', '0.00;-0.00;0.00;General', '0.00;General', 'General;0.00', '0;@']) expect([f, isGeneral(f)]).toEqual([f, false])
  })

  test('turned text has the height of its row; tilted, what the cell leaves it on every side, unless it goes out over the cells beside it', () => {
    expect(numberRoom(33, 93, 90, 17.6)).toBeCloseTo(92, 5)
    expect(numberRoom(33, 93, -90, 17.6)).toBeCloseTo(92, 5)
    expect(numberRoom(33, 93, 255, 17.6)).toBe(92)
    const up = (39 - 17.6 * Math.SQRT1_2) / Math.SQRT1_2
    expect(numberRoom(200, 40, 45, 17.6)).toBeCloseTo(up, 5)
    expect(numberRoom(33, 40, 45, 17.6, true)).toBeCloseTo(up, 5)
    expect(numberRoom(33, 40, 45, 17.6)).toBeCloseTo((28 - 17.6 * Math.SQRT1_2) / Math.SQRT1_2, 5)
    expect(numberRoom(64, 20, 0, 17.6)).toBe(59)
  })

  test('the web page shows them as the grid does: on one line, whole where the cell shrinks its text', async () => {
    const engine = new Engine(() => {})
    const css = [undefined, { whiteSpace: 'pre-wrap' }, { shrinkToFit: 1 }]
    const formats = ['0', '#,##0 "pc"', '#,##0']
    // (without a font to measure a character is 7.04 px wide)
    const cells = [[0, '12345678', 0, 1], [1, '1,234 pc', 1, 1], [2, '1,234,567', 2, 1], [3, '123456789', 0, 1]]
    const client = { call: async (method: string) => (method === 'xlsx.block' ? { sheet: 0, r0: 0, r1: 1, rows: [{ r: 0, cells }], complete: true } : method === 'xlsx.drawings' || method === 'xlsx.hrefs' ? [] : method === 'xlsx.sparklines' ? { styles: [], list: [] } : engine.call(method as any, [])) } as unknown as DocumentClient
    const colAxis = new Axis(62)
    colAxis.set(2, 30)
    const out = await sheetPrintable(client, () => 0, { rows: 1, cols: 4, rowAxis: new Axis(20), colAxis, merges: [], colStyles: [], gridLines: false, done: true }, { sheets: [], styles: css, formats, baseFont: {} } as unknown as WorkbookMeta, en)
    const html = renderToStaticMarkup(out.node as any)
    const td = [...html.matchAll(/<td[^>]*>(.*?)<\/td>/g)].map((m) => m[1])
    expect(td[0]).toMatch(/^<span style="white-space:pre;display:inline-block;transform:scaleX\(0\.99\d*\);transform-origin:left">12345678<\/span>$/)
    expect(td[1]).toMatch(/^<span style="white-space:pre;[^>]*>1,234 pc<\/span>$/)
    expect(td[2]).toMatch(/^<span style="white-space:pre;font-size:0\.3\d*em">1,234,567<\/span>$/)
    expect(td[3]).toMatch(/^#+$/)
  })

  test('without a font to measure (a server) eight digits fit the default width', () => {
    const cell = { w: 64, h: 20, px: 14.67, font: '11pt Calibri', baseFont: '11pt Calibri' }
    expect(fitCell('12345678', { ...cell, format: '0' }).text).toBe('12345678')
    expect(fitCell('1234567890', { ...cell, format: '0' }).text).toMatch(/^#+$/)
    expect(fitCell('1234567890', { ...cell, format: undefined }).text).toBe('1.23E+09')
  })
})

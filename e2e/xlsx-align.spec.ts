import { describe, expect, test } from 'bun:test'
import { book } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const ALIGN = ['', 'horizontal="fill"', 'horizontal="distributed"', 'vertical="justify" wrapText="1"']
const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>' +
  `<cellXfs count="${ALIGN.length}">${ALIGN.map((a) => (a ? `<xf><alignment ${a}/></xf>` : '<xf/>')).join('')}</cellXfs></styleSheet>`
const cell = (ref: string, s: number, text?: string) => (text === undefined ? `<c r="${ref}" s="${s}"/>` : `<c r="${ref}" s="${s}" t="inlineStr"><is><t>${text}</t></is></c>`)

async function open() {
  const rows =
    `<row r="1">${cell('A1', 1, '-=')}${cell('B1', 1)}${cell('C1', 0, 'end')}</row>` +
    `<row r="3">${cell('A3', 2, 'one two three four')}</row>` +
    `<row r="5" ht="60" customHeight="1">${cell('A5', 3, 'line one line two line three line four line five line six')}</row>` +
    `<row r="7">${cell('A7', 2, 'alone')}</row>`
  const blob = await book({ sheets: [{ name: 'S', rows, head: '<cols><col min="1" max="1" width="30" customWidth="1"/></cols>' }], styles: STYLES })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'align.xlsx' })
  await v.page.locator('.de-cell').first().waitFor()
  return v
}

/** of the element `sel`: its box, and the boxes of the words of its text */
const measure = (sel: string) => {
  const el = document.querySelector(sel)!
  const box = el.getBoundingClientRect()
  const range = document.createRange()
  const words: { word: string; left: number; right: number; top: number; bottom: number }[] = []
  const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
  for (let t = walk.nextNode() as Text | null; t; t = walk.nextNode() as Text | null)
    for (const m of t.data.matchAll(/\S+/g)) {
      range.setStart(t, m.index)
      range.setEnd(t, m.index + m[0].length)
      const r = range.getBoundingClientRect()
      words.push({ word: m[0], left: r.left - box.left, right: r.right - box.left, top: r.top - box.top, bottom: r.bottom - box.top })
    }
  return { width: box.width, height: box.height, words }
}
const cellSel = (row: number, col: number) => `.de-cell[aria-rowindex="${row + 1}"][aria-colindex="${col + 1}"]`

describe('Fill, Distributed and vertical Justify (#736)', () => {
  test('in the grid', async () => {
    const v = await open()
    const at = (row: number, col = 1) => v.page.evaluate(measure, cellSel(row, col))
    const filled = await at(1)
    // over A1 and B1, which is Fill too: more than A1 alone holds, and no further than C1
    expect(filled.words[0].word.length).toBeGreaterThan(30)
    expect(filled.words[0].word).toBe('-='.repeat(filled.words[0].word.length / 2))
    const end = await at(1, 3)
    const a = await v.page.locator(cellSel(1, 1)).boundingBox()
    const c = await v.page.locator(cellSel(1, 3)).boundingBox()
    expect(end.words[0].word).toBe('end')
    expect(filled.words[0].right).toBeGreaterThan(filled.width)
    expect(a!.x + filled.words[0].right).toBeLessThanOrEqual(c!.x + 1)
    const spread = await at(3)
    expect(spread.words.map((w) => w.word)).toEqual(['one', 'two', 'three', 'four'])
    expect(spread.words[0].left).toBeLessThan(5)
    expect(spread.words[3].right).toBeGreaterThan(spread.width - 5)
    const lone = (await at(7)).words[0]
    expect(Math.abs(lone.left - (spread.width - lone.right))).toBeLessThan(2)
    const lines = await at(5)
    expect(lines.words[0].top).toBeLessThan(4)
    expect(lines.words.at(-1)!.bottom).toBeGreaterThan(lines.height - 5)
    expect(lines.words.at(-1)!.bottom).toBeLessThanOrEqual(lines.height)
    await v.page.screenshot({ path: process.env.LOOK ? `${process.env.LOOK}/736-grid.png` : undefined })
    expect(v.errors).toEqual([])
  })

  test('in the web page', async () => {
    const v = await open()
    const { text } = await v.downloadAs('Web page (current sheet)')
    const page = await v.page.context().newPage()
    await page.setContent(text)
    const at = (row: number, col = 0) => page.evaluate(measure, `.de-print-table tr:nth-child(${row}) td:nth-child(${col + 1})`)
    const filled = await at(1)
    expect(filled.words[0].word.length).toBeGreaterThan(30)
    const spread = await at(3)
    expect(spread.words[0].left).toBeLessThan(6)
    expect(spread.words[3].right).toBeGreaterThan(spread.width - 6)
    const lines = await at(5)
    expect(lines.words[0].top).toBeLessThan(5)
    expect(lines.words.at(-1)!.bottom).toBeGreaterThan(lines.height - 6)
    expect(lines.words.at(-1)!.bottom).toBeLessThanOrEqual(lines.height)
    if (process.env.LOOK) await page.screenshot({ path: `${process.env.LOOK}/736-web.png` })
    await page.close()
    expect(v.errors).toEqual([])
  })
})

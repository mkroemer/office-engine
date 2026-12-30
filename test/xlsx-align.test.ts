/** The alignments Fill, Distributed and vertical Justify / Distributed, in the styles and on the pages made (#736). */
import { describe, expect, test } from 'bun:test'
import type { DrawItem, Page } from '../src/core/draw/types'
import { FontBook } from '../src/core/font/book'
import { Engine } from '../src/core/worker/engine'
import { workbookPages } from '../src/core/xlsx/draw'
import { parseSheetStyles } from '../src/core/xlsx/styles'
import { acrossEnd, fillTimes, spreadPitch } from '../src/core/xlsx/textrun'
import type { CellCss } from '../src/core/xlsx/types'
import { parseXml } from '../src/core/xml'
import { testFont } from './font-builder'
import { book } from './xlsx-builder'

/** every printable character 1 em wide (14.667 px), the space half of one */
const EM = testFont({ family: 'Calibri', advance: 1000, space: 500 })
const W = 11 * (96 / 72)

const ALIGN = [
  '',
  'horizontal="fill"',
  'horizontal="distributed"',
  'horizontal="distributed" indent="2"',
  'vertical="justify" wrapText="1"',
  'vertical="distributed" wrapText="1"',
  'horizontal="distributed" textRotation="45"',
]
const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
  `<cellXfs count="${ALIGN.length}">${ALIGN.map((a) => (a ? `<xf><alignment ${a}/></xf>` : '<xf/>')).join('')}</cellXfs></styleSheet>`

const cell = (ref: string, s: number, text?: string) => (text === undefined ? `<c r="${ref}" s="${s}"/>` : `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${text}</t></is></c>`)

/** the texts of the first page of a sheet of one row (`ht` points high), its first column `width` characters wide */
async function texts(cells: string, { width = 30, ht = 15 } = {}) {
  const engine = new Engine(() => {})
  const rows = `<row r="1" ht="${ht}" customHeight="1">${cells}</row>`
  const blob = await book({ sheets: [{ name: 'A', rows, head: `<cols><col min="1" max="1" width="${width}" customWidth="1"/></cols>` }], styles: STYLES })
  await engine.open(new Uint8Array(await blob.arrayBuffer()), { name: 'book.xlsx' })
  await engine.call('fonts.set', [[{ family: 'Calibri', src: EM }]])
  const wb = (engine as unknown as { xlsx: Parameters<typeof workbookPages>[0] }).xlsx
  const { pages } = await workbookPages(wb, [0], { fonts: new FontBook([{ family: 'Calibri', src: EM }]), part: async () => null, date: new Date(Date.UTC(2026, 0, 1)), file: 'book.xlsx', onWarning: () => {} })
  return placed(pages[0])
}

/** the texts of a page, each with its start and baseline; `clip`: the sides of the box it is cut to */
function placed(page: Page) {
  const out: { text: string; x: number; y: number; clip: number[]; end: number }[] = []
  const walk = (items: DrawItem[], x: number, y: number, clip: number[]) => {
    for (const it of items) {
      if (it.t === 'group') {
        const dx = it.transform?.[4] ?? 0
        const dy = it.transform?.[5] ?? 0
        const cut = it.clip ? [it.clip[0], it.clip[2]].map((s) => (s.k === 'Z' ? 0 : s.x + x)) : clip
        walk(it.items, x + dx, y + dy, cut)
      } else if (it.t === 'text') out.push({ text: it.text, x: x + it.x, y: y + it.y, clip, end: x + it.x + it.advances.reduce((a, b) => a + b, 0) })
    }
  }
  walk(page.items, 0, 0, [])
  return out
}

/** where the sheet's left edge is on the page, and how wide its first column is */
const frame = (t: { clip: number[] }) => ({ left: t.clip[0], wide: t.clip[1] - t.clip[0] })
const all = (list: { text: string }[]) => list.map((t) => t.text).join('')
const end = (list: { end: number }[]) => Math.max(...list.map((t) => t.end))
/** a cell's copies of a text, without the text of the cell that ends the row */
const copies = (list: { text: string }[]) => all(list.filter((t) => t.text !== 'end'))

describe('Fill, Distributed and vertical Justify (#736)', () => {
  test('the styles say them', () => {
    const css = parseSheetStyles(parseXml(STYLES), { colors: [] } as never).xfs.map((x) => x.css as CellCss)
    expect(css[1]).toMatchObject({ textAlign: 'left', fillText: 1 })
    expect(css[2]).toMatchObject({ textAlign: 'justify', distributed: 1, whiteSpace: 'pre-wrap' })
    expect(css[3]).toMatchObject({ paddingLeft: '20px', paddingRight: '20px' })
    expect(css[4]).toMatchObject({ alignItems: 'flex-start', valignSpread: 1 })
    expect(css[5]).toMatchObject({ alignItems: 'center', valignSpread: 1 })
    // (turned text is not spread, nor wrapped for it)
    expect(css[6].distributed).toBeUndefined()
    expect(css[6].whiteSpace).toBeUndefined()
  })

  test('how often a text is written, and how far lines are apart', () => {
    expect(fillTimes(20, 100)).toBe(5)
    expect(fillTimes(30, 100)).toBe(3)
    expect(fillTimes(300, 100)).toBe(1)
    expect(fillTimes(0, 100)).toBe(1)
    expect(fillTimes(0.01, 1e6)).toBe(1000)
    expect(spreadPitch(80, 18, 3)).toBe(31)
    expect(spreadPitch(80, 18, 1)).toBeUndefined()
    expect(spreadPitch(30, 18, 3)).toBeUndefined()
    const css = (c: number) => (c < 3 ? ({ fillText: 1 } as CellCss) : ({ centerAcross: 1 } as CellCss))
    expect(acrossEnd(0, 9, css, 'fillText')).toBe(2)
    expect(acrossEnd(2, 9, css)).toBe(9)
  })

  test('a Fill text is written as often as the cell has room, whole copies only', async () => {
    const t = await texts(cell('A1', 1, '-=') + cell('B1', 0, 'end'))
    const n = Math.floor((frame(t[0]).wide - 6) / (2 * W))
    expect(n).toBeGreaterThan(3)
    expect(copies(t)).toBe('-='.repeat(n))
  })

  test('and over the empty cells after it that are Fill too, no further', async () => {
    const one = await texts(cell('A1', 1, '-=') + cell('B1', 0, 'end'), { width: 8 })
    const three = await texts(cell('A1', 1, '-=') + cell('B1', 1) + cell('C1', 1) + cell('D1', 0, 'end'), { width: 8 })
    const last = three.find((t) => t.text === 'end')!
    expect(copies(three).length).toBeGreaterThan(copies(one).length)
    // cut where the first cell that is not Fill begins
    expect(three[0].clip[1]).toBeCloseTo(last.clip[0], 5)
    // a Fill text longer than its cell is cut there, not run over a cell that is not Fill
    const long = (await texts(cell('A1', 1, 'a text far longer than its cell') + cell('D1', 0, 'end'), { width: 8 }))[0]
    expect(frame(long).wide).toBeCloseTo(frame(one[0]).wide, 5)
  })

  test('a copy of a Fill text is as wide as the text with the space that ends it', async () => {
    for (const [text, wide] of [['ab ', 2.5], ['. ', 1.5]] as const) {
      const t = await texts(cell('A1', 1, text) + cell('B1', 0, 'end'))
      const n = Math.floor((frame(t[0]).wide - 6 + 0.5) / (wide * W))
      expect(copies(t).replace(/ /g, '')).toBe(text.trim().repeat(n))
    }
  })

  test('a Distributed text has its words at both edges, the last line too; a lone word is in the middle', async () => {
    const words = await texts(cell('A1', 2, 'one two six'))
    const { left, wide } = frame(words[0])
    expect(words[0].x - left).toBeCloseTo(3, 1)
    expect(end(words.slice(-1)) - left).toBeCloseTo(wide - 3, 1)
    const lone = await texts(cell('A1', 2, 'word'))
    expect(lone[0].x - frame(lone[0]).left).toBeCloseTo((frame(lone[0]).wide - 4 * W) / 2, 1)
    const indented = await texts(cell('A1', 3, 'one two six'))
    expect(indented[0].x - frame(indented[0]).left).toBeCloseTo(20, 1)
    expect(end(indented.slice(-1)) - frame(indented[0]).left).toBeCloseTo(frame(indented[0]).wide - 20, 1)
  })

  test('vertical Justify and Distributed put the first line at the top and the last at the bottom', async () => {
    const lines = async (s: number) => {
      const t = await texts(cell('A1', s, 'one two three four five six'), { width: 10, ht: 120 })
      return [...new Set(t.map((x) => Math.round(x.y * 100) / 100))]
    }
    const spread = await lines(4)
    // (the same text, at the bottom as General leaves it, its lines together)
    const plain = await lines(0)
    expect(spread.length).toBeGreaterThan(2)
    const gaps = spread.slice(1).map((y, i) => y - spread[i])
    for (const g of gaps) expect(g).toBeCloseTo(gaps[0], 1)
    // 160 px of row, 1 of padding: the first line's box at its top, the last line's at its bottom
    expect(spread.at(-1)! - spread[0]).toBeCloseTo(160 - 1 - W * 1.2, 1)
    expect(plain.length).toBe(1)
    expect(await lines(5)).toEqual(spread)
  })

  test('one line stays where it was: at the top for Justify, in the middle for Distributed', async () => {
    const top = (await texts(cell('A1', 4, 'one'), { ht: 60 }))[0]
    const middle = (await texts(cell('A1', 5, 'one'), { ht: 60 }))[0]
    expect(middle.y - top.y).toBeCloseTo((80 - 1 - W * 1.2) / 2, 1)
  })
})

/** Right-to-left text of cells in the PDF of a sheet: its order, the side it is at, what it runs over (#648) */
import { describe, expect, test } from 'bun:test'
import type { DrawItem, Page } from '../src/core/draw/types'
import { FontBook } from '../src/core/font/book'
import { Engine } from '../src/core/worker/engine'
import { SheetDrawer, workbookPages } from '../src/core/xlsx/draw'
import { cellAlign, readsRtl } from '../src/core/xlsx/textrun'
import { buildFont } from './font-tables'
import { printBook, row, S } from './xlsx-print-builder'

/** ASCII and the Hebrew letters, each half an em wide */
const codes = [...Array.from({ length: 95 }, (_, i) => 0x20 + i), ...Array.from({ length: 27 }, (_, i) => 0x5d0 + i)]
const FONT = buildFont({ advances: [500, ...codes.map(() => 500)], chars: codes.map((c, i) => [c, i + 1]) })

async function draw(rows: string, head = '<cols><col min="1" max="2" width="30" customWidth="1"/></cols>') {
  const engine = new Engine(() => {})
  await engine.open(await printBook({ sheets: [{ name: 'S', rows, head, tail: '<pageMargins left="0" right="0" top="0" bottom="0" header="0" footer="0"/>' }] }), { name: 'book.xlsx' })
  const wb = (engine as unknown as { xlsx: Parameters<typeof SheetDrawer.open>[0] }).xlsx
  const { pages } = await workbookPages(wb, [0], { fonts: new FontBook([{ family: 'Calibri', src: FONT }]), part: async () => null, date: new Date(0), file: 'book.xlsx' })
  return pages[0]
}

interface Glyph {
  ch: string
  x: number
  y: number
}

/** every glyph of a page, where it is drawn, as the character it stands for */
function glyphs(page: Page): Glyph[] {
  const out: Glyph[] = []
  const walk = (items: DrawItem[], dx: number, dy: number) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items, dx + (it.transform?.[4] ?? 0), dy + (it.transform?.[5] ?? 0))
      else if (it.t === 'text') {
        let x = dx + it.x
        it.glyphs.forEach((_, i) => {
          out.push({ ch: it.text[it.clusters[i]], x, y: Math.round(dy + it.y) })
          x += it.advances[i]
        })
      }
    }
  }
  walk(page.items, 0, 0)
  return out
}

/** the left and right edge of every clip of a page */
function clips(page: Page): [number, number][] {
  const out: [number, number][] = []
  const walk = (items: DrawItem[]) => {
    for (const it of items) {
      if (it.t !== 'group') continue
      const xs = (it.clip ?? []).flatMap((s) => ('x' in s ? [s.x] : []))
      if (xs.length) out.push([Math.min(...xs), Math.max(...xs)])
      walk(it.items)
    }
  }
  walk(page.items)
  return out
}

/** the lines of a page from the top, each as it is seen from the left (spaces between texts left out) */
function seen(page: Page): { text: string; left: number; right: number }[] {
  const lines = new Map<number, Glyph[]>()
  for (const g of glyphs(page)) lines.set(g.y, [...(lines.get(g.y) ?? []), g])
  return [...lines.entries()]
    .sort((a, b) => a[0] - b[0])
    .map(([, list]) => {
      list.sort((a, b) => a.x - b.x)
      const em = list.length > 1 ? Math.min(...list.slice(1).map((g, i) => g.x - list[i].x).filter((w) => w > 0.1)) : 0
      return { text: list.map((g) => g.ch).join(''), left: list[0].x, right: list[list.length - 1].x + em }
    })
}

const HE = 'שלום עולם'
/** the width of a column of 30 characters, px */
const WIDE = 30 * 7

describe('a cell of a sheet in its PDF', () => {
  test('right-to-left text with no alignment is drawn from the right, at the right of its cell', async () => {
    const [he, en] = seen(await draw(row(1, [HE]) + row(2, ['Total 123'])))
    expect(he.text).toBe('םלוע םולש')
    expect(en.text).toBe('Total 123')
    expect(en.left).toBeLessThan(5)
    expect(he.right).toBeGreaterThan(WIDE - 5)
  })

  test('numbers and Latin words keep their order inside it; a text that begins with neither reads left to right', async () => {
    const [mixed, late] = seen(await draw(row(1, ['שלום 50% abc (אב)']) + row(2, ['123 שלום.'])))
    // (as characters: a bracket of the right-to-left text stands for itself and is drawn as its mirror image)
    expect(mixed.text).toBe(')בא( abc50% םולש')
    expect(late.text).toBe('123 םולש.')
    expect(late.left).toBeLessThan(5)
  })

  test('the reading order and the alignment of the format say otherwise', async () => {
    const [rtl, ltr, left] = seen(await draw(row(1, [{ v: 'abc.', s: S.readsRtl }]) + row(2, [{ v: 'שלום.', s: S.readsLtr }]) + row(3, [{ v: 'שלום.', s: S.left }])))
    expect(rtl.text).toBe('.abc')
    expect(rtl.right).toBeGreaterThan(WIDE - 5)
    expect(ltr.text).toBe('םולש.')
    expect(ltr.left).toBeLessThan(5)
    expect(left.text).toBe('.םולש')
    expect(left.left).toBeLessThan(5)
  })

  test('one wider than its cell runs over the empty cell on its left, not over a full one', async () => {
    const long = 'אבגדהוזחטיכלמנסעפצקרשתאבגדהוזחטיכלמנסעפצקרשת'
    const narrow = '<cols><col min="1" max="1" width="30" customWidth="1"/><col min="2" max="2" width="10" customWidth="1"/></cols>'
    // (something in A2: the page begins at column A)
    const page = await draw(row(1, [null, long]) + row(2, ['x']), narrow)
    const [line] = seen(page)
    expect(line.left).toBeLessThan(WIDE)
    expect(line.right).toBeGreaterThan(WIDE + 60)
    // over the empty cell it is clipped to both, over none to its own
    expect(clips(page)).toContainEqual([0, WIDE + 70])
    expect(clips(await draw(row(1, ['x', long]), narrow))).toContainEqual([WIDE, WIDE + 70])
    expect(line.text).toBe([...long].reverse().join(''))
  })

  test('wrapped text: the first words on the first line, each line at the right', async () => {
    const [a, b] = seen(await draw(row(1, [{ v: 'אבגד הוזח טיכל מנסע', s: S.wrap }]), '<cols><col min="1" max="1" width="11" customWidth="1"/></cols>'))
    expect(a.text.trim()).toBe('חזוה דגבא')
    expect(b.text.trim()).toBe('עסנמ לכיט')
    expect(Math.abs(a.right - b.right)).toBeLessThan(1)
  })
})

test('the grid and the PDF take the side and the direction of a cell by one rule', () => {
  expect([readsRtl({}, 0, '  שלום'), readsRtl({}, 0, '1 שלום'), readsRtl({}, 1, '1'), readsRtl({ direction: 'rtl' }, 1, '1'), readsRtl({ direction: 'ltr' }, 0, 'שלום')]).toEqual([true, false, false, true, false])
  expect([cellAlign({}, 0, 'שלום'), cellAlign({}, 0, 'a'), cellAlign({}, 1, '1'), cellAlign({ textAlign: 'left' }, 0, 'שלום')]).toEqual(['right', 'left', 'right', 'left'])
})

test('a format that fills the width has its parts at the edges the other way round in a right-to-left cell, as the grid', async () => {
  const page = await draw(row(1, [{ v: 12, s: S.dotted }]) + row(2, [{ v: 5, s: S.dottedSum }]), '<cols><col min="1" max="1" width="30" customWidth="1"/></cols>')
  const all = glyphs(page)
  const [dotted, sum] = [...new Set(all.map((g) => g.y))].sort((a, b) => a - b).map((y) => all.filter((g) => g.y === y).sort((a, b) => a.x - b.x))
  // the number at the right, its dots from it to the left edge
  expect(dotted.slice(-2).map((g) => g.ch).join('')).toBe('12')
  expect(dotted.at(-1)!.x).toBeGreaterThan(180)
  expect(dotted[0].ch).toBe('.')
  expect(dotted[0].x).toBeLessThan(10)
  // the first part of the format, the sign, at the right; the number at the left
  expect(sum.at(-1)!.ch).toBe('$')
  expect(sum.at(-1)!.x).toBeGreaterThan(180)
  expect(sum[0].ch).toBe('5')
  expect(sum[0].x).toBeLessThan(10)
})

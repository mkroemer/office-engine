import { describe, expect, test } from 'bun:test'
import { PALETTES } from '../src/react/edit/palettes'
import { neighbor } from '../src/react/edit/popup'
import { de } from '../src/react/strings/de'
import { en } from '../src/react/strings/en'
import { zhCn } from '../src/react/strings/zh-cn'

const box = (x: number, y: number, h = 10) => ({ x, y, h })
/** a grid of `n` cells in rows of `cols` */
const grid = (n: number, cols: number, rtl = false) => Array.from({ length: n }, (_, i) => box((rtl ? cols - 1 - (i % cols) : i % cols) * 12, Math.floor(i / cols) * 12))

describe('#372 the arrows in a popup', () => {
  test('a grid: beside, on to the next row, above and below, the ends of a row', () => {
    const g = grid(16, 8)
    expect(neighbor(g, 2, 'ArrowRight')).toBe(3)
    expect(neighbor(g, 7, 'ArrowRight')).toBe(8)
    expect(neighbor(g, 8, 'ArrowLeft')).toBe(7)
    expect(neighbor(g, 2, 'ArrowDown')).toBe(10)
    expect(neighbor(g, 10, 'ArrowUp')).toBe(2)
    expect(neighbor(g, 10, 'Home')).toBe(8)
    expect(neighbor(g, 10, 'End')).toBe(15)
  })
  test('at an edge it stays', () => {
    const g = grid(16, 8)
    expect(neighbor(g, 0, 'ArrowLeft')).toBe(0)
    expect(neighbor(g, 0, 'ArrowUp')).toBe(0)
    expect(neighbor(g, 15, 'ArrowRight')).toBe(15)
    expect(neighbor(g, 15, 'ArrowDown')).toBe(15)
  })
  test('a wide button over the grid and a short row under it are reached and left', () => {
    const all = [box(42, -20, 24), ...grid(12, 8)]
    expect(neighbor(all, 0, 'ArrowDown')).toBe(4)
    expect(neighbor(all, 1, 'ArrowUp')).toBe(0)
    expect(neighbor(all, 8, 'ArrowDown')).toBe(12)
  })
  test('right to left: the arrows go where they point', () => {
    const g = grid(16, 8, true)
    expect(neighbor(g, 2, 'ArrowLeft', true)).toBe(3)
    expect(neighbor(g, 7, 'ArrowLeft', true)).toBe(8)
    expect(neighbor(g, 8, 'ArrowRight', true)).toBe(7)
    expect(neighbor(g, 10, 'Home', true)).toBe(8)
    expect(neighbor(g, 10, 'End', true)).toBe(15)
  })
})

test('#372 every color of every palette has a name in each language, and no two of a palette the same', () => {
  for (const t of [en, de, zhCn])
    for (const [palette, colors] of Object.entries(PALETTES)) {
      const names = colors.map((c) => (t.toolbar.colors as Record<string, string | undefined>)[c])
      expect({ palette, unnamed: colors.filter((_, i) => !names[i]) }).toEqual({ palette, unnamed: [] })
      expect(new Set(names).size).toBe(colors.length)
    }
})

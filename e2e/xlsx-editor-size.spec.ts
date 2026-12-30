/** the editor of a cell grows with its text: to the right, then down, then it scrolls (#852) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const FOX = 'The quick brown fox jumps over the lazy dog. '
const open = async (cells: (string | number)[][], viewport = { width: 1000, height: 640 }) => {
  const blob = await book({ sheets: [{ name: 'S', rows: rows(cells) }] })
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true }, { viewport })
}
/** the editor against the grid: its box, how much text it holds, and where it is scrolled to */
const editor = (v: Viewer) =>
  v.page.evaluate(() => {
    const el = document.querySelector<HTMLTextAreaElement>('textarea.de-cell-edit')!
    const [b, g] = [el.getBoundingClientRect(), document.querySelector('.de-grid')!.getBoundingClientRect()]
    // (the padding under the last line of a one-line editor is out of sight, as it was)
    return { w: b.width, h: b.height, right: g.right - b.right, bottom: g.bottom - b.bottom, top: b.top - g.top, hidden: el.scrollHeight - el.clientHeight, at: el.scrollTop, bar: el.offsetWidth - el.clientWidth }
  })
const value = (v: Viewer, text: string) => v.page.waitForFunction((t) => document.querySelector<HTMLTextAreaElement>('textarea.de-cell-edit')?.value === t, text)

test('a long text is seen whole: the editor goes to the right edge of the grid, then down', async () => {
  const v = await open([[1]])
  await v.clickCell('B2')
  await v.page.keyboard.type('Fox')
  await value(v, 'Fox')
  const small = await editor(v)
  // (a short one stays in its cell)
  const cell = await v.page.evaluate(() => document.querySelector('.de-cell')!.getBoundingClientRect().height)
  expect(small.h).toBeLessThan(cell + 4)
  const text = 'Fox' + FOX.repeat(6)
  await v.page.keyboard.insertText(FOX.repeat(6))
  await value(v, text)
  const long = await editor(v)
  expect(long.w).toBeGreaterThan(600)
  expect(long.right).toBeGreaterThanOrEqual(-1)
  expect(long.h).toBeGreaterThan(small.h * 1.5)
  expect(long.hidden).toBeLessThanOrEqual(1)
  expect(long.at).toBe(0)
  // it goes back as the text does
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.type('x')
  await value(v, 'x')
  expect((await editor(v)).w).toBe(small.w)
  expect((await editor(v)).h).toBe(small.h)
  expect(v.errors).toEqual([])
})

test('past the lower edge of the grid it scrolls, with the caret in view', async () => {
  // With Carlito the shorter text fits almost entirely in the grid.
  const text = FOX.repeat(140)
  const v = await open([[text]])
  await v.clickCell('A1')
  await v.page.keyboard.press('F2')
  await value(v, text)
  await v.page.keyboard.press('ControlOrMeta+End')
  const all = await editor(v)
  expect(all.bottom).toBeGreaterThanOrEqual(-1)
  expect(all.hidden).toBeGreaterThan(40)
  expect(all.bar).toBeGreaterThanOrEqual(0)
  expect(all.hidden - all.at).toBeLessThan(6)
  await v.page.keyboard.press('ControlOrMeta+Home')
  await v.page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>('textarea.de-cell-edit')!.scrollTop < 3)
  await v.page.keyboard.press('Escape')
  expect(v.errors).toEqual([])
})

test('in the last row in view it goes up, and stays in the grid', async () => {
  const v = await open([[1]])
  const last = await v.page.evaluate(() => {
    const g = document.querySelector('.de-grid')!.getBoundingClientRect()
    const all = [...document.querySelectorAll('.de-head-r')].filter((h) => h.getBoundingClientRect().bottom <= g.top + document.querySelector('.de-grid')!.clientHeight)
    return Math.max(...all.map((h) => Number(h.textContent)))
  })
  await v.clickCell(`B${last}`)
  await v.page.keyboard.insertText(FOX.repeat(8))
  await value(v, FOX.repeat(8))
  const it = await editor(v)
  expect(it.bottom).toBeGreaterThanOrEqual(-1)
  expect(it.hidden).toBeLessThanOrEqual(1)
  expect(v.errors).toEqual([])
})

test('a long formula: its colored references lie under the letters, line by line', async () => {
  const v = await open([[1, 2, 3]])
  const formula = '=' + Array.from({ length: 60 }, (_, i) => `A${i + 1}*$B$1`).join('+')
  await v.clickCell('B3')
  await v.page.keyboard.insertText(formula)
  await value(v, formula)
  const same = await v.page.evaluate(() => {
    const [a, b] = [document.querySelector<HTMLElement>('textarea.de-cell-edit')!, document.querySelector<HTMLElement>('.de-cell-hl')!]
    return [a, b].map((x) => [x.offsetWidth, x.offsetHeight, x.clientWidth, x.scrollHeight - x.clientHeight > 1])
  })
  expect(same[1]).toEqual(same[0])
  expect((await editor(v)).hidden).toBeLessThanOrEqual(1)
  expect(v.errors).toEqual([])
})

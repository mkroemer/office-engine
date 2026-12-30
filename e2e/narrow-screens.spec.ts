import { describe, expect, test } from 'bun:test'
import { sizedPdf } from '../test/pdf-builder'
import { book, rows } from '../test/xlsx-builder'
import { rowsToXlsx } from '../src/core/convert'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORTRAIT = [595, 842] as const
const LANDSCAPE = [842, 595] as const

/** opens a file made here */
const opened = (body: Uint8Array, name: string, width: number, height = 700) =>
  viewer({ src: `gen/${name}`, name, controller: 1 }, { viewport: { width, height }, touch: true, setup: (v) => v.ctx.route('**/gen/*', (r) => r.fulfill({ body: Buffer.from(body) })) })

/** a workbook of `n` sheets, the first of which gives long figures */
const sheets = (n: number, name = (i: number) => `Region ${i + 1}`) =>
  book({ sheets: Array.from({ length: n }, (_, i) => ({ name: name(i), rows: rows([i ? [i] : [123456789012.25, 987654321098.75, 555555555555.5]]) })) })

/** the left and right sides of page `n`, scrolled to */
async function sides(v: Viewer, n: number) {
  await v.page.evaluate((n) => window.__ctl.gotoPage(n), n)
  const page = v.page.locator(`.de-pdf-page[data-page="${n}"]`)
  await page.locator('canvas').waitFor()
  await v.page.waitForTimeout(300)
  const b = (await page.boundingBox())!
  return { left: b.x, right: b.x + b.width, ratio: b.width / b.height }
}

describe('a narrow viewer (#449)', () => {
  test('sheet: every tab is reached while cells are selected, and the figures are beside or under the tabs', async () => {
    for (const width of [320, 390, 1000]) {
      const v = await viewer({ src: 'samples/sample.xlsx' }, { viewport: { width, height: 700 }, touch: true })
      await v.page.locator('.de-cell', { hasText: 'North' }).first().tap()
      const stats = v.page.locator('.de-tab-stats')
      await v.page.waitForFunction(() => /Count: 1(?!\d)/.test(document.querySelector('.de-tab-stats')?.textContent ?? ''))
      const bar = (await stats.boundingBox())!
      expect(bar.x + bar.width).toBeLessThanOrEqual(width)
      const tab = (await v.page.getByRole('tab', { name: 'Notes' }).boundingBox())!
      expect(tab.x + tab.width).toBeLessThan(width)
      // (no higher than before beside them)
      if (width >= 640) expect((await v.page.locator('.de-tab-bar').boundingBox())!.height).toBe(34)
      // (under the tabs where there is no room beside them)
      expect(bar.y >= tab.y + tab.height - 1).toBe(width < 640)
      await v.page.touchscreen.tap(tab.x + tab.width / 2, tab.y + tab.height / 2)
      await v.page.waitForFunction(() => document.querySelector('.de-tab[aria-selected=true]')?.textContent === 'Notes')
      expect(v.errors).toEqual([])
    }
  })

  test('sheet: figures as long as they get leave the tabs their part in a wide viewer', async () => {
    const big = await rowsToXlsx([['123456789012.25', '987654321098.75', '555555555555.5']], 'Sums')
    const v = await opened(new Uint8Array(await big.arrayBuffer()), 'big.xlsx', 700)
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.waitForFunction(() => /Count: 3(?!\d)/.test(document.querySelector('.de-tab-stats')?.textContent ?? ''))
    /** whether the figures and the tabs have all they need: nothing of them scrolls */
    const whole = (v: Viewer, sel: string) => v.page.locator(sel).evaluate((el) => el.scrollWidth <= el.clientWidth)
    // one short sheet: the figures have the rest of the row
    expect(await whole(v, '.de-tab-stats')).toBe(true)
    expect(await whole(v, '.de-tabs')).toBe(true)
    // many sheets: the tabs have 40% of it, and the last one is scrolled to
    const many = await opened(new Uint8Array(await (await sheets(12)).arrayBuffer()), 'many.xlsx', 700)
    await many.page.keyboard.press('ControlOrMeta+a')
    await many.page.waitForFunction(() => /Count: 3(?!\d)/.test(document.querySelector('.de-tab-stats')?.textContent ?? ''))
    expect(Math.abs((await many.page.locator('.de-tabs').boundingBox())!.width - 280)).toBeLessThan(2)
    expect((await many.page.locator('.de-tab-bar').boundingBox())!.height).toBe(34)
    await many.page.getByRole('tab', { name: 'Region 12' }).scrollIntoViewIfNeeded()
    await many.page.getByRole('tab', { name: 'Region 12' }).tap()
    await many.page.waitForFunction(() => document.querySelector('.de-tab[aria-selected=true]')?.textContent === 'Region 12')
  })

  test('sheet: the part the tabs keep follows sheets added and renamed, and the viewer’s width', async () => {
    const v = await viewer({ src: 'gen/few.xlsx', name: 'few.xlsx', editable: true }, { viewport: { width: 860, height: 500 }, setup: async (v) => { const b = Buffer.from(await (await sheets(1)).arrayBuffer()); await v.ctx.route('**/gen/*', (r) => r.fulfill({ body: b })) } })
    /** the figures and the tabs are both whole (short names), or the tabs have 40% of the row */
    const is = (want: 'whole' | '40%') =>
      v.page.waitForFunction((want) => {
        const [row, tabs, figures] = ['.de-tab-bar', '.de-tabs', '.de-tab-stats'].map((x) => document.querySelector(x)!)
        return want === 'whole' ? [tabs, figures].every((el) => el.scrollWidth <= el.clientWidth) : Math.abs(tabs.getBoundingClientRect().width - row.clientWidth * 0.4) < 2
      }, want, { timeout: 5000 })
    await v.page.locator('.de-cell').first().click()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.waitForFunction(() => /Count: 3(?!\d)/.test(document.querySelector('.de-tab-stats')?.textContent ?? ''))
    await is('whole')
    const tab = v.page.getByRole('tab', { name: 'Region 1' })
    await tab.dblclick()
    await v.page.locator('.de-tabs input').fill('A sheet with quite a long name')
    await v.page.keyboard.press('Enter')
    await v.page.locator('.de-tab-add').click()
    await v.page.getByRole('tab', { name: 'A sheet' }).click()
    await v.page.locator('.de-cell').first().click()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.waitForFunction(() => /Count: 3(?!\d)/.test(document.querySelector('.de-tab-stats')?.textContent ?? ''))
    await is('40%')
    await v.page.setViewportSize({ width: 1060, height: 500 })
    await v.page.setViewportSize({ width: 860, height: 500 })
    await is('40%')
    await v.page.getByRole('tab', { name: 'A sheet' }).dblclick()
    await v.page.locator('.de-tabs input').fill('A')
    await v.page.keyboard.press('Enter')
    await is('whole')
    expect(v.errors).toEqual([])
  })

  test('sheet: a sheet deleted that is not the open one gives its room back to the figures', async () => {
    const v = await viewer({ src: 'gen/three.xlsx', name: 'three.xlsx', editable: true }, { viewport: { width: 860, height: 500 }, setup: async (v) => { const b = Buffer.from(await (await sheets(3, (i) => ['A', 'A sheet with quite a long name', 'B'][i]!)).arrayBuffer()); await v.ctx.route('**/gen/*', (r) => r.fulfill({ body: b })) } })
    const whole = () => v.page.waitForFunction(() => ['.de-tabs', '.de-tab-stats'].every((x) => { const el = document.querySelector(x)!; return el.scrollWidth <= el.clientWidth }), undefined, { timeout: 5000 })
    await v.page.locator('.de-cell').first().click()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.waitForFunction(() => /Count: 3(?!\d)/.test(document.querySelector('.de-tab-stats')?.textContent ?? ''))
    expect(Math.abs((await v.page.locator('.de-tabs').boundingBox())!.width - 344)).toBeLessThan(2)
    await v.page.getByRole('tab', { name: 'A sheet' }).click({ button: 'right' })
    await v.page.getByRole('menuitem', { name: 'Delete' }).click()
    await v.page.locator('.de-dialog button', { hasText: 'Delete' }).click()
    await v.page.getByRole('tab', { name: 'A sheet' }).waitFor({ state: 'detached' })
    // (the first sheet is still open, so no other tab has changed)
    expect(await v.page.locator('.de-tab[aria-selected=true]').textContent()).toBe('A')
    await v.page.waitForFunction(() => /Count: 3(?!\d)/.test(document.querySelector('.de-tab-stats')?.textContent ?? ''))
    await whole()
    expect(v.errors).toEqual([])
  })

  test('document: the Find field is not under the outline button', async () => {
    const v = await viewer({ src: 'samples/sample.docx' }, { viewport: { width: 320, height: 600 }, touch: true })
    await v.page.locator('.de-outline-toggle').waitFor()
    await v.page.keyboard.press('ControlOrMeta+f')
    const field = v.page.locator('.de-find input').first()
    await field.waitFor()
    const hit = await field.evaluate((el) => { const b = el.getBoundingClientRect(); return [4, b.width / 2, b.width - 4].map((x) => document.elementFromPoint(b.left + x, b.top + b.height / 2) === el) })
    expect(hit).toEqual([true, true, true])
    // closed, the button is there again
    await v.page.keyboard.press('Escape')
    await field.waitFor({ state: 'detached' })
    await v.page.locator('.de-outline-toggle').tap()
    await v.page.locator('.de-outline').waitFor()
  })

  test('PDF at Fit: a wider page later in the file is in view as a whole, and does not push the others out', async () => {
    const v = await opened(sizedPdf([PORTRAIT, PORTRAIT, PORTRAIT, LANDSCAPE, PORTRAIT]), 'mixed.pdf', 390)
    const first = await sides(v, 1)
    const wide = await sides(v, 4)
    expect(wide.left).toBeGreaterThanOrEqual(0)
    expect(wide.right).toBeLessThanOrEqual(390)
    expect(wide.ratio).toBeCloseTo(842 / 595, 1)
    // its size is known now: the pages around it are where they were
    for (const n of [1, 3, 5]) {
      const at = await sides(v, n)
      expect(at.left).toBeCloseTo(first.left, 0)
      expect(at.right).toBeCloseTo(first.right, 0)
    }
    expect(await v.page.locator('[data-testid=de-pdf]').evaluate((el) => el.scrollWidth <= el.clientWidth)).toBe(true)
    expect(v.errors).toEqual([])
  })

  test('PDF at a zoom of its own: every page starts in view, the wide one is scrolled to its end', async () => {
    const v = await opened(sizedPdf([PORTRAIT, LANDSCAPE, PORTRAIT]), 'mixed.pdf', 390)
    await v.page.evaluate(() => window.__ctl.setZoom(1))
    await v.page.waitForFunction(() => window.__ctl.snapshot().zoom?.effective === 1)
    const wide = await sides(v, 2)
    const last = await sides(v, 3)
    expect(wide.right - wide.left).toBeCloseTo((842 * 96) / 72, 0)
    for (const p of [wide, last]) {
      expect(p.left).toBeGreaterThanOrEqual(0)
      expect(p.left).toBeLessThan(40)
    }
    expect(await v.page.locator('[data-testid=de-pdf]').evaluate((el) => el.scrollWidth)).toBeGreaterThanOrEqual(Math.round(wide.right))
    expect(v.errors).toEqual([])
  })
})

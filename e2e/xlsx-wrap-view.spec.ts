import { describe, expect, test } from 'bun:test'
import { book } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const t = (ref: string, v: string) => `<c r="${ref}" t="inlineStr"><is><t>${v}</t></is></c>`
const rows = Array.from({ length: 400 }, (_, i) => `<row r="${i + 1}">${t(`A${i + 1}`, `row ${i + 1} with a text that takes several lines once it is wrapped`)}${t(`B${i + 1}`, 'x')}</row>`).join('')

describe('Wrap text on many cells, scrolled down under a frozen row (#726)', () => {
  test('the active cell stays in view as the rows above it grow, and after Undo', async () => {
    const head = '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView></sheetViews>'
    const blob = await book({ sheets: [{ name: 'S', rows, head }] })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'v.xlsx', editable: true })
    await v.page.locator('.de-cell').first().waitFor()
    // well down the sheet, the active cell near the bottom of the view
    await v.page.locator('.de-cell', { hasText: /^x$/ }).first().hover()
    await v.page.mouse.wheel(0, 3000)
    await v.page.waitForTimeout(500)
    const low = await v.page.evaluate(() => {
      const shown = [...document.querySelectorAll<HTMLElement>('.de-cell[aria-colindex="2"]')].filter((e) => e.getBoundingClientRect().bottom < innerHeight - 80)
      return Math.max(...shown.map((e) => Number(e.getAttribute('aria-rowindex')))) - 1
    })
    await v.page.locator(`.de-cell[aria-rowindex="${low + 1}"][aria-colindex="2"]`).click()
    // and the cells above it selected with it: the caret stays at the bottom
    await v.page.locator(`.de-cell[aria-rowindex="${low - 20 + 1}"][aria-colindex="2"]`).click({ modifiers: ['Shift'] })
    // (scrolled on, so that rows of the selection are above the view)
    await v.page.mouse.wheel(0, 300)
    await v.page.waitForTimeout(500)
    /** where the active cell is in the grid's view: 0 to 1 when all of it is seen */
    const seen = () =>
      v.page.evaluate((r) => {
        const cell = document.querySelector(`.de-cell[aria-rowindex="${r + 1}"][aria-colindex="2"]`)?.getBoundingClientRect()
        const grid = document.querySelector('[role="grid"]')!.getBoundingClientRect()
        return !!cell && cell.top >= grid.top && cell.bottom <= Math.min(grid.bottom, innerHeight)
      }, low)
    expect(low).toBeGreaterThan(150)
    expect(await seen()).toBe(true)
    await v.btn('Wrap text').click()
    await v.page.waitForTimeout(1500)
    // (the rows did grow)
    expect((await v.page.locator(`.de-cell[aria-rowindex="${low + 1}"][aria-colindex="2"]`).boundingBox())!.height).toBeGreaterThan(80)
    if (process.env.LOOK) await v.page.screenshot({ path: `${process.env.LOOK}/726-wrap-scrolled.png` })
    expect(await seen()).toBe(true)
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(1500)
    expect(await seen()).toBe(true)
    expect(v.errors).toEqual([])
  })
})

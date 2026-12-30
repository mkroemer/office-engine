/** A drag held past an edge of the grid scrolls the sheet and goes on: cells, the fill handle, headings, frozen panes, a sheet at another zoom (#719) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (more: { head?: string } = {}, editable = true) => {
  const lines = Array.from({ length: 300 }, (_, r) => Array.from({ length: 40 }, (_, c) => r + c))
  const file = await book({ sheets: [{ name: 'S', rows: rows(lines), ...more }] })
  const body = Buffer.from(await file.arrayBuffer())
  const v = await viewer({ src: 'gen/long.xlsx', name: 'long.xlsx', editable }, { setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body })) })
  await v.waitShown('A1', '0')
  return v
}
const ref = (v: Viewer) => v.page.locator('.de-fx-ref').innerText()
const grid = async (v: Viewer) => (await v.page.locator('.de-grid').boundingBox())!
const place = (v: Viewer) => v.page.locator('.de-grid').evaluate((e) => [Math.round(e.scrollLeft), Math.round(e.scrollTop)])
/** waits until the name of the selection is one that `is`, which is source */
const until = (v: Viewer, is: string) => v.page.waitForFunction((is) => new Function('ref', `return ${is}`)(document.querySelector('.de-fx-ref')!.textContent), is)
const last = `Number(/\\d+$/.exec(ref)[0])`

test('cells: down and to the right, to be read too; it ends when the button is let go', async () => {
  for (const editable of [true, false]) {
    const v = await open({}, editable)
    const g = await grid(v)
    const at = await v.cellPoint('B5')
    await v.page.mouse.move(at.x, at.y)
    await v.page.mouse.down()
    await v.page.mouse.move(at.x, g.y + g.height + 60, { steps: 4 })
    await until(v, `ref.startsWith('B5:B') && ${last} > 60`)
    await v.page.mouse.move(g.x + g.width + 60, at.y + 40, { steps: 4 })
    await until(v, `/^B5:[A-Z]{2}/.test(ref)`)
    await v.page.mouse.up()
    const was = [await ref(v), ...(await place(v))]
    await v.page.mouse.move(at.x, g.y + g.height + 60, { steps: 4 })
    await v.page.waitForTimeout(300)
    expect([await ref(v), ...(await place(v))]).toEqual(was)
    expect(v.errors).toEqual([])
  }
})

test('the fill handle: the cells come as the sheet scrolls, and are filled', async () => {
  const v = await open()
  const g = await grid(v)
  await v.clickCell('A2')
  const h = (await v.page.locator('[data-fill]').boundingBox())!
  await v.page.mouse.move(h.x + h.width / 2, h.y + h.height / 2)
  await v.page.mouse.down()
  await v.page.mouse.move(h.x, g.y + g.height + 80, { steps: 4 })
  await v.page.waitForFunction(() => document.querySelector('.de-grid')!.scrollTop > 900)
  await v.page.mouse.up()
  await until(v, `ref.startsWith('A2:A') && ${last} > 60`)
  const row = Number(/\d+$/.exec(await ref(v))![0])
  // (a lone number is copied; the last row is cut by the edge)
  await v.waitShown(`A${row - 1}`, '1')
  expect(v.errors).toEqual([])
})

test('back up under frozen rows: the rows that scroll first, then the frozen ones', async () => {
  const v = await open({ head: '<sheetViews><sheetView workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' })
  await v.page.locator('.de-grid').evaluate((e) => (e.scrollTop = 1200))
  await v.page.waitForTimeout(200)
  const g = await grid(v)
  const x = g.x + 90
  await v.page.mouse.move(x, g.y + g.height / 2)
  await v.page.mouse.down()
  await v.page.mouse.move(x, g.y - 20, { steps: 4 })
  // (never the frozen rows while there is something to scroll back to)
  const seen = await v.page.evaluate(async () => {
    const out: [number, string][] = []
    while (document.querySelector('.de-grid')!.scrollTop > 0) {
      out.push([document.querySelector('.de-grid')!.scrollTop, document.querySelector('.de-fx-ref')!.textContent!])
      await new Promise((r) => requestAnimationFrame(r))
    }
    return out
  })
  expect(seen.filter(([top, r]) => top > 40 && /A[12](:|$)/.test(r))).toEqual([])
  await until(v, `/^A1:/.test(ref)`)
  await v.page.mouse.up()
  expect(v.errors).toEqual([])
})

test('headings pick whole rows and columns beyond the edge, along their own way only', async () => {
  const v = await open()
  const g = await grid(v)
  const row = await v.cellPoint('A4')
  await v.page.mouse.move(g.x + 12, row.y)
  await v.page.mouse.down()
  await v.page.mouse.move(g.x - 30, g.y + g.height + 60, { steps: 4 })
  await until(v, `${last} > 60`)
  await v.page.mouse.up()
  expect((await place(v))[0]).toBe(0)
  await v.page.locator('.de-grid').evaluate((e) => (e.scrollTop = 0))
  await v.page.waitForTimeout(200)
  const col = await v.cellPoint('C1')
  await v.page.mouse.move(col.x, g.y + 10)
  await v.page.mouse.down()
  await v.page.mouse.move(g.x + g.width + 60, g.y - 30, { steps: 4 })
  await v.page.waitForFunction(() => document.querySelector('.de-grid')!.scrollLeft > 400)
  await v.page.mouse.up()
  expect((await place(v))[1]).toBe(0)
  expect(await ref(v)).toMatch(/^C1:[A-Z]{2}/)
  expect(v.errors).toEqual([])
})

test('a reference of a formula, and a sheet at another zoom', async () => {
  const v = await open({ head: '<sheetViews><sheetView zoomScale="60" workbookViewId="0"/></sheetViews>' })
  const g = await grid(v)
  await v.clickCell('D2')
  await v.page.keyboard.type('=SUM(')
  const at = await v.cellPoint('A5')
  await v.page.mouse.move(at.x, at.y)
  await v.page.mouse.down()
  await v.page.mouse.move(at.x, g.y + g.height + 40, { steps: 4 })
  await v.page.waitForFunction(() => Number(/A5:A(\d+)$/.exec([...document.querySelectorAll('textarea')].map((x) => x.value).find((x) => x.startsWith('=SUM(')) ?? '')?.[1]) > 90)
  // the reference ends at the row the grid's edge is at
  const shown = await v.page.evaluate(() => {
    const box = document.querySelector('.de-grid')!.getBoundingClientRect()
    return Math.round((box.height / 0.6 + document.querySelector('.de-grid')!.scrollTop) / 20)
  })
  await v.page.mouse.up()
  const end = await v.page.evaluate(() => Number(/A5:A(\d+)$/.exec([...document.querySelectorAll('textarea')].map((x) => x.value).find((x) => x.startsWith('=SUM('))!)![1]))
  expect(Math.abs(end - shown)).toBeLessThan(8)
  expect(v.errors).toEqual([])
})

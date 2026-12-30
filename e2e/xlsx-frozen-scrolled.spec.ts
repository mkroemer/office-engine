/** Rows frozen from another row than the first (`<sheetView topLeftCell>`): seen from that row on, back when unfrozen (#626) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const items = Array.from({ length: 80 }, (_, i) => [`Item ${i + 1}`, i + 1])
const open = async (view: string, tail = '', data: (string | number)[][] = items) => {
  const body = Buffer.from(await (await book({ sheets: [{ name: 'S', head: `<sheetViews>${view}</sheetViews>`, rows: rows(data), tail }] })).arrayBuffer())
  const v = await viewer({ src: 'gen/frozen.xlsx', name: 'frozen.xlsx', editable: true }, { viewport: { width: 1400, height: 600 }, setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body })) })
  await v.page.locator('.de-ebar').first().waitFor()
  return v
}
type V = Awaited<ReturnType<typeof open>>
/** the numbers of the row headers, from the top of the view */
const heads = (v: V) =>
  v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('[data-row]')].map((e) => [e.getBoundingClientRect().top, Number(e.textContent)] as const).sort((a, b) => a[0] - b[0]).map((x) => x[1]).slice(0, 4))

test('row 20 is frozen, the sheet goes on under it; the rows above are back once nothing is frozen', async () => {
  const v = await open('<sheetView workbookViewId="0" topLeftCell="A20"><pane ySplit="1" topLeftCell="A21" activePane="bottomLeft" state="frozen"/></sheetView>')
  await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A20')
  expect(await heads(v)).toEqual([20, 21, 22, 23])
  // scrolled: row 20 stays
  await v.page.locator('.de-grid').evaluate((el) => void (el.scrollTop = 400))
  await v.page.waitForFunction(() => document.querySelector('[data-row="45"]'))
  const at = await heads(v)
  expect(at[0]).toBe(20)
  expect(at[1]).toBeGreaterThan(35)
  // Ctrl+Home and the arrows do not leave what can be seen; a click is on the cell under it
  await v.clickCell('B42')
  await v.page.waitForFunction(() => (document.querySelector('.de-fx-input') as HTMLTextAreaElement).value === '42')
  await v.page.keyboard.press('ControlOrMeta+Home')
  // the first cell that scrolls, under the frozen row
  await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A21')
  await v.page.keyboard.press('ArrowUp')
  await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A20')
  await v.clickCell('B20')
  await v.page.waitForFunction(() => (document.querySelector('.de-fx-input') as HTMLTextAreaElement).value === '20')
  await v.pick('View: freeze, gridlines', 'Unfreeze')
  await v.page.waitForFunction(() => document.querySelector('[data-row="1"]'))
  await v.page.locator('.de-grid').evaluate((el) => void (el.scrollTop = 0))
  await v.page.waitForFunction(() => document.querySelector('[data-row="0"]'))
  expect(await heads(v)).toEqual([1, 2, 3, 4])
  expect(v.errors).toEqual([])
})

test('printed: the rows out of view as well', async () => {
  const v = await open('<sheetView workbookViewId="0" topLeftCell="A20"><pane ySplit="1" topLeftCell="A21" activePane="bottomLeft" state="frozen"/></sheetView>')
  await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A20')
  await v.page.evaluate(() => {
    ;(window as any).__printed = null
    new MutationObserver((ms) => {
      for (const m of ms)
        for (const n of m.addedNodes) {
          if ((n as HTMLElement).tagName !== 'IFRAME') continue
          const w = (n as HTMLIFrameElement).contentWindow!
          w.print = () => {
            ;(window as any).__printed = '<!doctype html>' + w.document.documentElement.outerHTML
          }
          w.document.execCommand = () => false
        }
    }).observe(document.body, { childList: true })
  })
  await v.page.keyboard.press('ControlOrMeta+p')
  await v.page.waitForFunction(() => (window as any).__printed, null, { timeout: 30_000 })
  // (a word before a number is a piece of its own, set by its place: no space between them)
  const texts = await v.page.evaluate(() => [...new DOMParser().parseFromString((window as any).__printed, 'text/html').querySelectorAll('.de-print-page text')].map((t) => t.textContent!.replace(/\s/g, '')))
  expect(texts).toEqual(expect.arrayContaining(['Item1', 'Item19', 'Item20', 'Item80']))
  expect(v.errors).toEqual([])
})

const SCROLLED = '<sheetView workbookViewId="0" topLeftCell="A20"><pane ySplit="1" topLeftCell="A21" activePane="bottomLeft" state="frozen"/></sheetView>'
/** the text a copy puts on the clipboard */
const copied = async (v: V) => {
  await v.page.evaluate(() => {
    ;(window as any).__text = null
    document.addEventListener('copy', (e) => ((window as any).__text = e.clipboardData!.getData('text/plain')), { once: true })
  })
  await v.page.keyboard.press('ControlOrMeta+c')
  await v.page.waitForFunction(() => (window as any).__text !== null)
  return v.page.evaluate(() => (window as any).__text as string)
}

test('rows out of view are not ones a filter hides: copied with their column, filled, totalled as a plain sum', async () => {
  const v = await open(SCROLLED, '<autoFilter ref="A1:B80"/>')
  await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A20')
  await v.page.locator('[data-col="1"]').click()
  expect((await copied(v)).trimEnd().split(/\r?\n/)).toEqual(items.map((x) => String(x[1])))
  // the sum under a column no row of which is hidden
  await v.clickCell('B25')
  await v.page.keyboard.press('ControlOrMeta+End')
  await v.page.keyboard.press('ArrowDown')
  await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'B81')
  await v.page.keyboard.press('Alt+=')
  await v.page.keyboard.press('Enter')
  await v.waitShown('B81', '3240')
  await v.clickCell('B81')
  await v.page.waitForFunction(() => /^=SUM\(/.test((document.querySelector('.de-fx-input') as HTMLTextAreaElement).value))
  expect(v.errors).toEqual([])
})

test('Sort takes the rows above the first one in view along', async () => {
  const v = await open(SCROLLED, '', [['Name', 'Qty'], ...items.slice(1)])
  await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A20')
  await v.clickCell('B25')
  await v.pick('Sort range', 'Sort range Z → A')
  // (80 in row 2, so 62 in row 20)
  await v.waitShown('B20', '62')
  await v.waitShown('B25', '57')
  expect(v.errors).toEqual([])
})

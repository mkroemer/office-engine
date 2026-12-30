/** Grouped rows and columns (#197): the margin beside the headers, `+` / `−` and the levels */
import { expect, test } from 'bun:test'
import type { Page } from 'playwright-core'
import { book } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const cells = Array.from({ length: 8 }, (_, i) => {
  const r = i + 1
  const attrs = r === 2 || r === 5 ? ' outlineLevel="1"' : r === 3 || r === 4 ? ' outlineLevel="2"' : ''
  return `<row r="${r}"${attrs}><c r="A${r}"><v>${r}</v></c><c r="B${r}" t="inlineStr"><is><t>b${r}</t></is></c></row>`
}).join('')

const open = async (editable: boolean, before?: (page: Page) => Promise<unknown>) => {
  const body = Buffer.from(await (await book({ sheets: [{ name: 'S', head: '<cols><col min="2" max="3" width="10" outlineLevel="1" customWidth="1"/></cols>', rows: cells }] })).arrayBuffer())
  const v = await viewer({ src: 'gen/outline.xlsx', name: 'outline.xlsx', editable }, { viewport: { width: 1000, height: 600 }, setup: async (v) => {
      await before?.(v.page)
      await v.page.route('**/gen/**', (r) => r.fulfill({ body }))
    } })
  await v.page.getByRole('button', { name: 'Outline level 1' }).first().waitFor()
  return v
}
type V = Awaited<ReturnType<typeof open>>
const shown = (v: V, what: 'row' | 'col') => v.page.evaluate((what) => [...document.querySelectorAll<HTMLElement>(`[data-${what}]`)].filter((e) => e.getBoundingClientRect().width * e.getBoundingClientRect().height > 0).map((e) => e.textContent).slice(0, what === 'row' ? 6 : 4), what)
const rowsAre = (v: V, want: string[]) => v.page.waitForFunction((want) => [...document.querySelectorAll<HTMLElement>('[data-row]')].filter((e) => e.offsetHeight > 0).map((e) => e.textContent).slice(0, want.length).join() === want.join(), want)
const btn = (v: V, name: string) => v.page.getByRole('button', { name, exact: true })

for (const editable of [false, true])
  test(`groups fold and open, ${editable ? 'as an edit that Undo takes back' : 'in a viewer, changing what is shown only'}`, async () => {
    const v = await open(editable)
    await rowsAre(v, ['1', '2', '3', '4', '5', '6'])
    // the two row groups: the inner one first (nearer the headers), shut
    expect(await btn(v, 'Hide group').count()).toBe(3)
    const inner = () => v.page.locator('.de-ol-btn[aria-expanded]').filter({ hasText: /[+−]/ })
    expect(await inner().count()).toBe(3)
    // row group of level 2 stands at row 5
    const at = await v.page.locator('[data-row="4"]').boundingBox()
    const boxes = await Promise.all((await inner().all()).map(async (b) => ({ b, box: (await b.boundingBox())! })))
    const at5 = boxes.find((x) => Math.abs(x.box.y + x.box.height / 2 - (at!.y + at!.height / 2)) < 2)!
    await at5.b.click()
    await rowsAre(v, ['1', '2', '5', '6'])
    if (editable) {
      await v.page.keyboard.press('ControlOrMeta+z')
      await rowsAre(v, ['1', '2', '3', '4'])
      await v.page.keyboard.press('ControlOrMeta+y')
      await rowsAre(v, ['1', '2', '5', '6'])
    }
    await btn(v, 'Show group').click()
    await rowsAre(v, ['1', '2', '3', '4'])
    // the levels: 1 shuts everything, the last opens it all
    await btn(v, 'Outline level 1').first().click()
    await rowsAre(v, ['1', '6', '7', '8'])
    await btn(v, 'Outline level 3').click()
    await rowsAre(v, ['1', '2', '3', '4'])
    // columns: B and C are a group, stood for by D
    const colsBefore = await shown(v, 'col')
    expect(colsBefore).toEqual(['A', 'B', 'C', 'D'])
    const colButton = v.page.locator('.de-ol-btn[aria-expanded]').filter({ hasText: /[+−]/ })
    const d = await v.page.locator('[data-col="3"]').boundingBox()
    for (const b of await colButton.all()) {
      const box = (await b.boundingBox())!
      if (box.y < d!.y && box.x >= d!.x) await b.click()
    }
    await v.page.waitForFunction(() => !document.querySelector('[data-col="1"]'))
    expect(await shown(v, 'col')).toEqual(['A', 'D', 'E', 'F'])
    expect(v.errors).toEqual([])
  })

test('the margin stays while the outline is read again: the grid does not move aside and back', async () => {
  const v = await open(true)
  await v.page.evaluate(() => {
    const w = window as unknown as { gone: number }
    w.gone = 0
    new MutationObserver(() => document.querySelector('.de-ol-margin') || w.gone++).observe(document.body, { subtree: true, childList: true })
  })
  await btn(v, 'Outline level 1').first().click()
  await rowsAre(v, ['1', '6', '7', '8'])
  await btn(v, 'Outline level 3').click()
  await rowsAre(v, ['1', '2', '3', '4'])
  expect(await v.page.evaluate(() => (window as unknown as { gone: number }).gone)).toBe(0)
  expect(v.errors).toEqual([])
})

test('a button of the margin pressed right after another one, while the outline is read again, is not lost', async () => {
  const v = await open(true)
  await rowsAre(v, ['1', '2', '3', '4', '5', '6'])
  await v.page.evaluate(() => {
    const rows = () => [...document.querySelectorAll<HTMLElement>('[data-row]')].filter((e) => e.offsetHeight > 0).map((e) => e.textContent).slice(0, 4).join()
    const button = (name: string) => document.querySelector<HTMLElement>(`.de-ol-btn[aria-label="${name}"]`)
    // in the moment the rows are gone
    const seen = new MutationObserver(() => {
      if (rows() !== '1,6,7,8' || !button('Show group')) return
      seen.disconnect()
      button('Show group')!.click()
    })
    seen.observe(document.querySelector('.de-grid')!, { subtree: true, childList: true, attributes: true, characterData: true })
    button('Outline level 1')!.click()
  })
  await rowsAre(v, ['1', '2', '5', '6'])
  expect(v.errors).toEqual([])
})

test('a button pressed after the outline was read again and before it is drawn goes by what was read: the group in it stays shut', async () => {
  const v = await open(true, (page) =>
    page.addInitScript(() => {
      // (what the worker answers is handled, then the button is pressed, before anything is drawn)
      const own = Object.getOwnPropertyDescriptor(Worker.prototype, 'onmessage')!
      Object.defineProperty(Worker.prototype, 'onmessage', {
        ...own,
        set(this: Worker, fn: (e: MessageEvent) => void) {
          own.set!.call(this, (e: MessageEvent) => {
            fn.call(this, e)
            const w = window as unknown as { press?: boolean }
            const outline = (e.data as { result?: { below?: boolean } } | null)?.result?.below !== undefined
            const button = document.querySelector<HTMLElement>('.de-ol-btn[aria-label="Show group"]')
            if (w.press && outline && button) queueMicrotask(() => button.click())
          })
        },
      })
    }),
  )
  await rowsAre(v, ['1', '2', '3', '4', '5', '6'])
  await v.page.evaluate(() => ((window as unknown as { press?: boolean }).press = true))
  await btn(v, 'Outline level 1').first().click()
  await rowsAre(v, ['1', '2', '5', '6'])
  expect(v.errors).toEqual([])
})

for (const editable of [false, true])
  test(`the margin from the keyboard, ${editable ? 'editing' : 'viewing'}: in with Alt+Shift+O, along with the arrows, out with Escape`, async () => {
    const v = await open(editable)
    await rowsAre(v, ['1', '2', '3', '4', '5', '6'])
    await v.page.locator('.de-grid').click({ position: { x: 300, y: 200 } })
    const on = () => v.page.evaluate(() => document.activeElement?.getAttribute('aria-label') ?? '')
    // one tab stop, whatever the number of buttons
    expect(await v.page.locator('.de-ol-btn[tabindex="0"]').count()).toBe(1)
    await v.page.keyboard.press('Alt+Shift+O')
    expect(await on()).toBe('Outline level 1')
    await v.page.keyboard.press('Enter')
    await rowsAre(v, ['1', '6', '7', '8'])
    expect(await on()).toBe('Outline level 1')
    await v.page.keyboard.press('End')
    await v.page.keyboard.press('Home')
    for (let i = 0; i < 20 && (await on()) !== 'Show group'; i++) await v.page.keyboard.press('ArrowDown')
    await v.page.keyboard.press('Space')
    // (the outer group opens, the collapsed one in it stays shut)
    await rowsAre(v, ['1', '2', '5', '6'])
    expect(await v.page.locator('.de-ol-btn[tabindex="0"]').count()).toBe(1)
    await v.page.keyboard.press('Escape')
    expect(await on()).not.toContain('group')
    await v.page.keyboard.press('ArrowDown')
    expect(await v.page.evaluate(() => !!document.activeElement?.closest('.de-grid') && !document.activeElement.matches('.de-ol-btn'))).toBe(true)
    expect(v.errors).toEqual([])
  })

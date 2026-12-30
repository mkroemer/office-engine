/** Pages of a document loaded while its viewer is hidden, scaled or zoomed by the host page (#422) */
import { expect, test } from 'bun:test'
import { bareDocx, para, table } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const TEXT = 'The tenant pays the rent on the first day of each month, in advance and without deduction, to the account the landlord names, and keeps the rooms as they were given.'
const BODY =
  Array.from({ length: 90 }, (_, i) => para(`[${i}] ${i % 3 ? 'One line' : `${TEXT} ${TEXT}`}`, i % 20 ? '' : '<w:pStyle w:val="Heading1"/>')).join('') +
  table(Array.from({ length: 40 }, (_, i) => [`row ${i}`, i % 4 ? 'b' : TEXT])) +
  para('The end')
const STYLES = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'

/** opens the document in a page whose viewer has the style `css` from the start */
async function open(css: string) {
  const body = Buffer.from(await (await bareDocx(BODY, { styles: STYLES })).arrayBuffer())
  const v = await viewer({ src: 'gen/hidden.docx', name: 'case.docx', controller: true }, {
    wait: false,
    viewport: { width: 1100, height: 700 },
    setup: async (v) => {
      await v.page.route('**/gen/hidden.docx', (r) => r.fulfill({ body }))
      await v.page.addInitScript((css) => addEventListener('DOMContentLoaded', () => document.head.insertAdjacentHTML('beforeend', `<style id="host">.de-root{${css}}</style>`)), css)
    },
  })
  await v.page.waitForFunction(() => window.__events?.some((e) => e.type === 'load'))
  return v
}
type V = Awaited<ReturnType<typeof open>>
/** the host's style is another one from now on */
const host = (v: V, css: string) => v.page.evaluate((css) => void (document.getElementById('host')!.textContent = css && `.de-root{${css}}`), css)
const ready = (v: V) => v.page.waitForFunction(() => (window.__ctl.snapshot().page?.count ?? 0) > 0)
/** the first text of each page, and how the last one ends */
const pages = async (v: V) => {
  await ready(v)
  const n = await v.page.evaluate(() => window.__ctl.snapshot().page!.count)
  const out: string[] = []
  for (let i = 1; i <= n; i++) {
    await v.page.evaluate((i) => window.__ctl.gotoPage(i), i)
    const body = v.page.locator(`.de-page[data-page="${i}"] .de-page-body`)
    await body.waitFor({ state: 'attached' })
    out.push(((await body.textContent()) ?? '').slice(0, 60))
  }
  expect(await v.page.locator(`.de-page[data-page="${n}"] .de-page-body`).textContent()).toEndWith('The end')
  return out
}

test('loaded hidden and then shown, a document has the pages it has when it is loaded in view (#422)', async () => {
  const seen = await open('')
  const want = await pages(seen)
  expect(want.length).toBeGreaterThan(4)
  const v = await open('display:none !important')
  await v.page.waitForTimeout(700)
  // (no page is made up while nothing can be measured)
  expect(await v.page.evaluate(() => window.__ctl.snapshot().page!.count)).toBe(0)
  await host(v, '')
  expect(await pages(v)).toEqual(want)
  // its text is not longer than its page
  const over = await v.page.evaluate(() => [...document.querySelectorAll('.de-page')].map((p) => p.querySelector('.de-page-body')!.getBoundingClientRect().bottom - p.getBoundingClientRect().bottom))
  for (const o of over) expect(o).toBeLessThan(0)
  expect([...seen.errors, ...v.errors]).toEqual([])
})

test('in a box shown scaled or zoomed the pages are the same, and the outline goes to its heading (#422)', async () => {
  const want = await pages(await open(''))
  for (const css of ['transform:scale(.5);transform-origin:0 0', 'transform:scale(1.3,.8);transform-origin:0 0', 'zoom:.6']) {
    const v = await open(css)
    expect(await pages(v)).toEqual(want)
    await v.page.locator('.de-outline-toggle').dispatchEvent('click')
    await v.page.locator('.de-outline-item', { hasText: '[60]' }).dispatchEvent('click')
    await v.page.waitForTimeout(400)
    const at = await v.page.evaluate(() => {
      const sc = document.querySelector<HTMLElement>('.de-scroll')!
      const h = [...document.querySelectorAll('.de-page [data-pa]')].find((e) => e.textContent!.startsWith('[60]'))!
      return ((h.getBoundingClientRect().top - sc.getBoundingClientRect().top) * sc.offsetHeight) / sc.getBoundingClientRect().height
    })
    expect(Math.abs(at - 24)).toBeLessThan(26)
    expect(at).toBeGreaterThan(0)
    expect(v.errors).toEqual([])
  }
})

test('in a dialog that opens from nothing while the document loads, and one that is scaled later (#422)', async () => {
  const want = await pages(await open(''))
  const v = await open('transform:scale(0)')
  await v.page.waitForTimeout(400)
  await host(v, 'transition:transform .5s;transform:scale(1)')
  expect(await pages(v)).toEqual(want)
  await host(v, 'transform:scale(.4)')
  await v.page.waitForTimeout(200)
  expect(await pages(v)).toEqual(want)
  expect(v.errors).toEqual([])
})

test('changed while it is hidden (a step undone and done again by the host), its page is as long as its text (#422)', async () => {
  const body = Buffer.from(await (await bareDocx(Array.from({ length: 60 }, (_, i) => para(`[${i}] line`)).join(''))).arrayBuffer())
  const v = await viewer({ src: 'gen/hidden.docx', name: 'case.docx', controller: true, editable: true, onSave: true }, {
    viewport: { width: 1100, height: 700 },
    setup: (v) => v.page.route('**/gen/hidden.docx', (r) => r.fulfill({ body })),
  })
  await ready(v)
  await v.selectText('[3] line', 'end')
  for (let i = 0; i < 5; i++) await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('a long text '.repeat(60))
  const show = (display: string) => v.page.evaluate((d) => void (document.querySelector<HTMLElement>('.de-root')!.style.display = d), display)
  await show('none')
  await v.page.evaluate(() => { const c = window.__ctl; c.undo(); c.undo(); c.undo(); c.redo() })
  await v.page.waitForTimeout(300)
  await show('')
  const left = () => v.page.evaluate(() => document.querySelector('.de-page')!.getBoundingClientRect().bottom - document.querySelector('.de-page-body')!.getBoundingClientRect().bottom)
  await v.page.waitForFunction(() => document.querySelector('.de-page-body')!.getBoundingClientRect().height > 100)
  await v.page.waitForTimeout(300)
  // (the bottom margin: an inch, at the zoom of the fit)
  expect(await left()).toBeGreaterThan(96)
  expect(v.errors).toEqual([])
})

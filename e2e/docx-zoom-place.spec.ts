/** The place being read stays where it is on screen when the zoom changes (#409) */
import { expect, test } from 'bun:test'
import { bareDocx, para, table } from '../test/docx-builder'
import { useBrowser, viewer, type Params, type Viewer } from './harness'

useBrowser()

const HEAD = { styles: '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>' }
const TEXT = 'The tenant pays the rent on the first day of each month, in advance and without deduction, to the account the landlord names.'
/** `n` numbered paragraphs, a heading before each tenth, and tables between them */
const body = (n: number) => Array.from({ length: n }, (_, i) => (i % 10 ? '' : para(`Part ${i / 10 + 1}`, '<w:pStyle w:val="Heading1"/>')) + para(`[${i}] ${TEXT}`, '<w:spacing w:after="120"/>') + (i % 25 === 24 ? table([[`left ${i}`, `right ${i}`], ['a', 'b']]) : '')).join('')
async function open(n: number, params: Params = {}, zoom: number | 'fit' = 1) {
  const b64 = Buffer.from(await (await bareDocx(body(n), HEAD)).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', controller: true, ...params }, { viewport: { width: 1100, height: 700 } })
  await v.page.waitForFunction(() => (window.__ctl.snapshot().page?.count ?? 0) > 1)
  if (zoom !== 'fit') await zoomTo(v, zoom)
  return v
}
const zoomTo = async (v: Viewer, z: number | 'fit') => {
  await v.page.evaluate((x) => window.__ctl.setZoom(x), z)
  await shown(v, z)
}
const shown = async (v: Viewer, z: number | 'fit') => {
  await v.page.waitForFunction((x) => window.__ctl.snapshot().zoom!.value === x, z)
  await v.page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))))
}
const scrollTo = async (v: Viewer, y: number) => {
  await v.page.evaluate((to) => void (document.querySelector('.de-scroll')!.scrollTop = to), y)
  await v.page.waitForTimeout(250)
}
/** how far the paragraph starting with `text` is from the top left corner of the view */
const at = (v: Viewer, text: string) =>
  v.page.evaluate((t) => {
    const p = [...document.querySelectorAll('.de-page [data-pa]')].find((e) => e.textContent!.startsWith(t))
    const s = document.querySelector('.de-scroll')!.getBoundingClientRect()
    const r = p?.getBoundingClientRect()
    return r ? { x: r.left - s.left, y: r.top - s.top } : null
  }, text)
/** the paragraph and the character under the middle of the view (`down`: that far from its top) */
const middle = (v: Viewer, down?: number) =>
  v.page.evaluate((down) => {
    const s = document.querySelector('.de-scroll')!
    const b = s.getBoundingClientRect()
    const r = document.caretRangeFromPoint(b.left + s.clientWidth / 2, b.top + (down ?? s.clientHeight / 2))!
    return { text: r.startContainer.textContent!.slice(0, 5), o: r.startOffset }
  }, down)
const scrollTop = (v: Viewer) => v.page.evaluate(() => document.querySelector('.de-scroll')!.scrollTop)

test('a heading gone to in the outline stays there through three steps in and back (#409)', async () => {
  const v = await open(60)
  await v.page.locator('.de-outline-toggle').click()
  await v.page.locator('.de-outline-item', { hasText: 'Part 3' }).click()
  await v.page.waitForTimeout(400)
  const from = (await at(v, 'Part 3'))!
  expect(from.y).toBeCloseTo(24, 0)
  const status = await v.status()
  for (const z of [1.1, 1.25, 1.5]) {
    await v.btn('Zoom in').click()
    await shown(v, z)
    expect(Math.abs((await at(v, 'Part 3'))!.y - from.y)).toBeLessThan(1.5)
    expect(await v.status()).toBe(status)
  }
  await zoomTo(v, 1)
  expect(Math.abs((await at(v, 'Part 3'))!.y - from.y)).toBeLessThan(1.5)
  expect(v.errors).toEqual([])
})

test('the text in the middle of the view stays there, also by the fit, and after the whole document was in view (#409)', async () => {
  const v = await open(120)
  // (the middle of the view well inside a line: at the smallest zoom a line is 4 px high)
  await scrollTo(v, 3290)
  const y = await scrollTop(v)
  const from = await middle(v)
  for (const z of [2, 0.5, 'fit', 3, 0.25, 1.75, 1] as const) {
    await zoomTo(v, z)
    const now = await middle(v)
    expect(now.text).toBe(from.text)
    // (a letter is a few pixels wide; across, the lines of a page wider than the view are shown from their start)
    if (z === 'fit' || z <= 1) expect(Math.abs(now.o - from.o)).toBeLessThan(z === 0.25 ? 8 : 4)
    else expect((await at(v, from.text))!.x).toBeCloseTo(24, 0)
  }
  expect(Math.abs((await scrollTop(v)) - y)).toBeLessThan(1.5)
  // scrolled in between: the new middle is the one that stays
  await zoomTo(v, 0.5)
  await scrollTo(v, 900)
  const next = await middle(v)
  expect(next.text).not.toBe(from.text)
  await zoomTo(v, 1.5)
  expect((await middle(v)).text).toBe(next.text)
  expect(v.errors).toEqual([])
})

test('a caret in view stays where it is; one scrolled away does not call the view back (#409)', async () => {
  const v = await open(60, { editable: true, onSave: true })
  await scrollTo(v, 1500)
  await v.page.locator('.de-page [data-pa]', { hasText: '[22]' }).first().scrollIntoViewIfNeeded()
  await v.selectText('[22] The tenant', 'end')
  await v.page.waitForTimeout(200)
  const caret = () =>
    v.page.evaluate(() => {
      const r = getSelection()!.getRangeAt(0).getClientRects()[0]
      const s = document.querySelector('.de-scroll')!.getBoundingClientRect()
      return { x: r.left - s.left, y: (r.top + r.bottom) / 2 - s.top }
    })
  const from = await caret()
  for (const z of [1.5, 3, 0.75, 1]) {
    await zoomTo(v, z)
    const now = await caret()
    expect(Math.abs(now.y - from.y)).toBeLessThan(2)
    // (a page not much wider than the view, or narrower, has less way to go)
    if (z === 3) expect(Math.abs(now.x - from.x)).toBeLessThan(2)
  }
  await v.page.keyboard.type(' now')
  await v.page.waitForTimeout(200)
  expect((await v.page.locator('.de-page [data-pa]', { hasText: '[22]' }).first().innerText()).startsWith('[22] The tenant now pays')).toBe(true)
  await scrollTo(v, 200)
  const mid = await middle(v)
  await zoomTo(v, 1.5)
  expect((await middle(v)).text).toBe(mid.text)
  expect(v.errors).toEqual([])
})

test('the start of the document stays its start, and a narrower window that fits the pages anew keeps the place (#409)', async () => {
  const v = await open(60, {}, 'fit')
  await zoomTo(v, 1.5)
  expect(await scrollTop(v)).toBe(0)
  await zoomTo(v, 'fit')
  await scrollTo(v, 2000)
  // (the bar over a narrow view has two rows: the view is less high)
  const from = await middle(v, 300)
  const wide = await v.page.evaluate(() => window.__ctl.snapshot().zoom!.effective)
  await v.page.setViewportSize({ width: 560, height: 700 })
  await v.page.waitForFunction((z) => window.__ctl.snapshot().zoom!.effective < z - 0.2, wide)
  await v.page.waitForTimeout(200)
  expect((await middle(v, 300)).text).toBe(from.text)
  await v.page.setViewportSize({ width: 1100, height: 700 })
  await v.page.waitForFunction((z) => window.__ctl.snapshot().zoom!.effective === z, wide)
  await v.page.waitForTimeout(200)
  expect((await middle(v, 300)).text).toBe(from.text)
  expect(v.errors).toEqual([])
})

test('in a box the host shows at half its size the place stays too (#409)', async () => {
  const v = await open(60)
  await v.page.evaluate(() => Object.assign(document.querySelector<HTMLElement>('.de-root')!.style, { transform: 'scale(.5)', transformOrigin: '0 0' }))
  await scrollTo(v, 1800)
  const mid = () =>
    v.page.evaluate(() => {
      const b = document.querySelector('.de-scroll')!.getBoundingClientRect()
      return document.caretRangeFromPoint((b.left + b.right) / 2, (b.top + b.bottom) / 2)!.startContainer.textContent!.slice(0, 5)
    })
  const from = await mid()
  for (const z of [2, 0.75, 1]) {
    await zoomTo(v, z)
    expect(await mid()).toBe(from)
  }
  expect(v.errors).toEqual([])
})

const scrollLeft = (v: Viewer) => v.page.evaluate(() => document.querySelector('.de-scroll')!.scrollLeft)
const across = async (v: Viewer, x: number) => {
  await v.page.evaluate((to) => void (document.querySelector('.de-scroll')!.scrollLeft = to), x)
  await v.page.waitForTimeout(150)
}
/** how far across its page the middle of the view is (0…1) */
const part = (v: Viewer) =>
  v.page.evaluate(() => {
    const s = document.querySelector('.de-scroll')!
    const b = s.getBoundingClientRect()
    const mid = b.left + s.clientWidth / 2
    const p = [...document.querySelectorAll('.de-page')].map((e) => e.getBoundingClientRect()).find((r) => r.top <= b.top + 300 && r.bottom >= b.top + 300)!
    return (mid - p.left) / p.width
  })

test('a sideways scroll between two zooms is kept, at any place of the document, and so is one back to the start of the lines (#409)', async () => {
  for (const [width, first, to, next] of [[700, 1.5, 9999, 1.75], [1100, 2, 580, 2.1]] as const) {
    const v = await open(120)
    await v.page.setViewportSize({ width, height: 700 })
    for (const down of [2000, 0]) {
      await zoomTo(v, 1)
      await scrollTo(v, down)
      await zoomTo(v, first)
      const start = await scrollLeft(v)
      await across(v, to)
      const right = await scrollLeft(v)
      expect(right).toBeGreaterThan(start + 100)
      const from = await part(v)
      await zoomTo(v, next)
      expect(Math.abs((await part(v)) - from)).toBeLessThan(0.01)
      expect(await scrollLeft(v)).toBeGreaterThan(right)
      // (and back: the same place)
      await zoomTo(v, first)
      expect(Math.abs((await scrollLeft(v)) - right)).toBeLessThan(1.5)
      await across(v, start)
      await zoomTo(v, next)
      expect((await at(v, (await middle(v)).text))!.x).toBeGreaterThan(0)
    }
    expect(v.errors).toEqual([])
  }
})

test('another search whose match is in view already is what the next zoom goes by (#409)', async () => {
  const v = await open(60)
  await scrollTo(v, 1800)
  const y = await scrollTop(v)
  /** the numbers of the paragraphs whole in view, the first and the last */
  const [first, last] = await v.page.evaluate(() => {
    const b = document.querySelector('.de-scroll')!.getBoundingClientRect()
    const all = [...document.querySelectorAll('.de-page [data-pa]')].filter((e) => /^\[\d+\]/.test(e.textContent!) && e.getBoundingClientRect().top > b.top + 60 && e.getBoundingClientRect().bottom < b.bottom - 30)
    return [all[0], all.at(-1)!].map((e) => /^\[\d+\]/.exec(e.textContent!)![0])
  })
  await v.page.locator('.de-scroll').focus()
  await v.page.keyboard.press('ControlOrMeta+f')
  const search = async (q: string) => {
    await v.page.locator('.de-find input').first().fill(q)
    await v.page.waitForTimeout(400)
  }
  await search(first)
  await zoomTo(v, 1.1)
  await zoomTo(v, 1)
  expect(Math.abs((await scrollTop(v)) - y)).toBeLessThan(1.5)
  await search(last)
  const from = (await at(v, last))!
  await zoomTo(v, 3)
  expect(Math.abs((await at(v, last))!.y - from.y)).toBeLessThan(20)
  expect(v.errors).toEqual([])
})

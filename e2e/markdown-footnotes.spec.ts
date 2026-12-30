/** Footnotes of a Markdown file (#841) in the view: on the pages (#158), the ways between a mark and its note, editing, print and downloads. */
import { readFile } from 'node:fs/promises'
import { expect, test } from 'bun:test'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const filler = Array.from({ length: 60 }, (_, i) => `Line ${i}.\n`).join('\n')
const MD = `# Report[^h]\n\nOne sentence.[^a] And **bold[^b]**, again[^a].\n\n- item\n\nEnd[^none]\n\n[^a]: The *note* with [a link](https://example.com).\n\n    A second paragraph.\n[^h]: On the heading.\n[^b]: The zebra.\n`
const LONG = `First.[^x]\n\n${filler}\nLast.[^y]\n\n[^x]: note of the first.\n[^y]: note of the last.\n`

const open = (md: string, params: Record<string, string | boolean> = {}) =>
  viewer({ src: 'gen/a.md', name: 'a.md', controller: true, ...params }, {
    viewport: { width: 1000, height: 700 },
    setup: async (v) => {
      await v.page.context().grantPermissions(['clipboard-read', 'clipboard-write'])
      await v.page.route('**/gen/a.md', (r) => r.fulfill({ body: md, contentType: 'text/markdown' }))
    },
  })
const EDIT = { editable: true, onSave: true }
/** the notes on the pages drawn, a note that goes on on the next page once for each */
const listed = async (v: Viewer) => (await v.page.locator('.de-page [data-footnote]').allInnerTexts()).map((t) => t.replace(/\s+/g, ' ').trim())
const notesShown = (v: Viewer) => v.page.locator('.de-page [data-footnote]').first().waitFor({ state: 'attached' })
const body = async (v: Viewer) => (await v.page.locator('.de-page-body').allInnerTexts()).join('\n')
/** the notes listed are `want` (their numbers follow an edit a moment later) */
const lists = async (v: Viewer, want: string[]) => {
  for (let k = 0; k < 40 && JSON.stringify(await listed(v)) !== JSON.stringify(want); k++) await v.page.waitForTimeout(50)
  expect(await listed(v)).toEqual(want)
}
async function download(v: Viewer, action: string) {
  const [d] = await Promise.all([v.page.waitForEvent('download'), v.page.evaluate((a) => void window.__ctl.fileAction(a as 'text:md'), action)])
  return (await readFile((await d.path())!)).toString()
}
/** whether the element is in the part of the document that is seen; `end`: scrolled to the end until it is */
const seen = (v: Viewer, css: string, end = false) =>
  v.page.waitForFunction(({ css, end }) => {
    const box = document.querySelector('.de-scroll')!
    const { top, bottom } = box.getBoundingClientRect()
    const r = document.querySelector(css)?.getBoundingClientRect()
    if (r && r.top >= top && r.bottom <= bottom) return true
    if (end) box.scrollTop = 1e6
    return false
  }, { css, end }, { polling: 100 })

/** to the last page, whose note is `css` (more pages come while the document is laid out, and a jump may still be under way) */
const toEnd = (v: Viewer, css: string) => seen(v, css, true)

test('the marks are numbers, and each note stands at the foot of the page of its mark', async () => {
  const v = await open(MD)
  await lists(v, ['1 On the heading.', '2 The note with a link. A second paragraph.', '3 The zebra.'])
  expect(await body(v)).toContain('One sentence.2 And bold3, again2.')
  expect(await body(v)).toContain('End[^none]')
  expect(await body(v)).not.toContain('zebra')
  for (const zoom of [0.5, 1.5]) {
    await v.page.evaluate((z) => window.__ctl.setZoom(z), zoom)
    await v.page.waitForFunction((w) => Math.abs(document.querySelector('.de-page')!.getBoundingClientRect().width - w) < 1, 816 * zoom)
    const [page, text, notes] = await v.page.evaluate(() => ['.de-page', '.de-page-body', '.de-page-notes'].map((s) => document.querySelector(s)!.getBoundingClientRect().toJSON()))
    expect(notes.left).toBeGreaterThan(page.left)
    expect(notes.top).toBeGreaterThan(text.top)
    // (above the bottom margin, an inch)
    expect(Math.abs(page.bottom - notes.bottom - 96 * zoom)).toBeLessThan(3)
  }
  expect(v.errors).toEqual([])
})

test('a note called several times, on later pages and in a table too, is there once, on the page of its first mark', async () => {
  const v = await open(`First.[^x] Again.[^x]\n\n| a |\n| - |\n| b[^x] |\n\n${filler}\nLast.[^x] And[^y]\n\n[^x]: note of the first.\n[^y]: note of the last.\n`)
  await lists(v, ['1 note of the first.'])
  expect(await v.page.locator('.de-page[data-page="1"] a[data-note-to="1"]').count()).toBe(3)
  await toEnd(v, '[data-footnote="2"]')
  const last = v.page.locator('.de-page:has([data-footnote="2"])')
  expect(await last.locator('.de-page-body').innerText()).toMatch(/Last\.1 And2/)
  expect(await last.locator('[data-footnote="1"]').count()).toBe(0)
  // (its mark there leads to the page of the first)
  await last.locator('a[data-note-to="1"]').click()
  await seen(v, '[data-footnote="1"]')
  expect(v.errors).toEqual([])
})

test('a mark leads to its note and the number of a note back to its mark, by click and by key', async () => {
  const v = await open(LONG)
  await v.page.locator('a[data-note-to="1"]').click()
  await seen(v, '[data-footnote="1"]')
  // (the keyboard goes along: Tab comes to the note's own number, Enter goes back)
  await v.page.waitForFunction(() => document.activeElement?.matches('[data-footnote="1"]'))
  await v.page.keyboard.press('Tab')
  await v.page.waitForFunction(() => document.activeElement?.matches('[data-footnote="1"] .de-note-back'))
  await v.page.keyboard.press('Enter')
  await seen(v, 'a[data-note-to="1"]')
  await v.page.waitForFunction(() => document.activeElement?.matches('a[data-note-to="1"]'))
  await v.page.keyboard.press('Enter')
  await seen(v, '[data-footnote="1"]')
  await toEnd(v, '[data-footnote="2"]')
  await v.page.locator('[data-footnote="2"] .de-note-back').click()
  await v.page.waitForFunction(() => document.activeElement?.matches('a[data-note-to="2"]'))
  await seen(v, 'a[data-note-to="2"]')
  expect(v.errors).toEqual([])
})

test('a link to a heading in the text of a note goes there, by click and by key', async () => {
  for (const params of [{}, EDIT]) {
    const v = await open(`# Top part\n\n${filler}\n## The *end* part\n\nLast.[^y]\n\n[^y]: See [the top](#top-part).\n`, params)
    for (const key of [false, true]) {
      await toEnd(v, '[data-footnote]')
      const link = v.page.locator('[data-footnote] a[data-anchor]')
      if (key) await link.press('Enter')
      else await link.click()
      await seen(v, '.de-page [data-pa="0"]')
    }
    expect(v.errors).toEqual([])
    await v.page.close()
  }
})

test('back from a note while editing: the mark comes into view, and text typed at it stays with it', async () => {
  const v = await open(LONG, EDIT)
  await v.page.evaluate(() => { document.querySelector('.de-scroll')!.scrollTop = 0 })
  await notesShown(v)
  await v.page.locator('[data-footnote="1"] .de-note-back').scrollIntoViewIfNeeded()
  await v.page.locator('[data-footnote="1"] .de-note-back').click()
  await seen(v, '.de-page [data-note="foot-1"]')
  await v.selectText('First.', 'end')
  await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.type('Z')
  await v.page.waitForFunction(() => /^First\.1Z/.test(document.querySelector('.de-page-body')!.textContent!))
  expect(await download(v, 'text:md')).toBe(LONG.replace('First.[^x]', 'First.[^x]Z'))
  expect(v.errors).toEqual([])
})

test('Find stays with the text, as in a Word file: a word of a note is not found', async () => {
  const v = await open(LONG)
  await notesShown(v)
  await v.page.evaluate(() => document.querySelector<HTMLElement>('.de-scroll')!.focus())
  await v.page.keyboard.press('ControlOrMeta+f')
  const field = v.page.locator('.de-find input').first()
  await field.fill('Last.')
  await v.page.waitForFunction(() => /1\s*\/\s*1/.test((document.querySelector('.de-find') as HTMLElement).innerText))
  await field.fill('of the last')
  await v.page.waitForFunction(() => !/1\s*\/\s*1/.test((document.querySelector('.de-find') as HTMLElement).innerText))
  expect(v.errors).toEqual([])
})

test('everything selected while reading is the text with its marks, as in a Word file; the words of a note are copied from the note', async () => {
  const v = await open(MD)
  await notesShown(v)
  const copied = async () => {
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.page.waitForTimeout(200)
    return v.page.evaluate(() => navigator.clipboard.readText())
  }
  await v.page.locator('.de-page .de-p').first().click()
  await v.page.keyboard.press('ControlOrMeta+a')
  const all = await copied()
  expect(all).toMatch(/One sentence\.2[^]*End\[\^none\]/)
  expect(all).not.toContain('zebra')
  await v.page.locator('[data-footnote="3"]').getByText('zebra').dblclick()
  expect((await copied()).trim()).toBe('zebra')
})

test('a mark deleted takes its note along, and undo brings both back; text typed meanwhile leaves the notes', async () => {
  const v = await open(MD, EDIT)
  await notesShown(v)
  await v.selectText('item', 'end')
  await v.page.keyboard.type(' more')
  await v.page.waitForFunction(() => /item more/.test(document.querySelector('.de-pages')!.textContent!))
  expect(await listed(v)).toHaveLength(3)
  await v.selectText('Report', 'end')
  await v.page.keyboard.press('Delete')
  await lists(v, ['1 The note with a link. A second paragraph.', '2 The zebra.'])
  expect(await download(v, 'text:md')).toBe(MD.replace('[^h]', '').replace('[^h]: On the heading.\n', '').replace('item', 'item more'))
  await v.btn('Undo').click()
  await lists(v, ['1 On the heading.', '2 The note with a link. A second paragraph.', '3 The zebra.'])
  expect(await download(v, 'text:md')).toBe(MD.replace('item', 'item more'))
  expect(v.errors).toEqual([])
})

test('a sentence cut and pasted elsewhere, or copied, keeps its footnote', async () => {
  const v = await open(MD, EDIT)
  await v.selectText('One sentence.')
  await v.page.keyboard.press('Shift+ArrowRight')
  await v.page.keyboard.press('ControlOrMeta+x')
  // (the caret is put back where the text was once that is drawn: a selection made before is lost)
  await v.page.waitForFunction(() => !/One sentence/.test(document.querySelector('.de-pages')!.textContent!))
  await v.page.waitForTimeout(150)
  await v.selectText('item', 'end')
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.waitForFunction(() => /itemOne sentence\.\d/.test(document.querySelector('.de-pages')!.textContent!))
  expect(await download(v, 'text:md')).toBe(MD.replace('One sentence.[^a] And', 'And').replace('item', 'itemOne sentence.[^a]'))
  await v.selectText('End', 'end')
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.waitForFunction(() => /EndOne sentence\.\d/.test(document.querySelector('.de-pages')!.textContent!))
  expect(await download(v, 'text:md')).toContain('EndOne sentence.[^a][^none]')
  expect(await v.page.locator('[data-footnote]').count()).toBe(3)
  expect(v.errors).toEqual([])
})

test('downloads have each note once', async () => {
  const v = await open(MD)
  await notesShown(v)
  for (const action of ['text:txt', 'html']) {
    const text = await download(v, action)
    expect(text.match(/On the heading\./g)).toHaveLength(1)
    expect(text.match(/The zebra\./g)).toHaveLength(1)
  }
  expect(v.errors).toEqual([])
})

test('a file without footnotes has none on its page', async () => {
  const v = await open('Text[^1] here.\n\n[^2]: Nobody marks this.\n')
  expect(await v.pagesText()).toMatch(/Text\[\^1\] here\.[^]*\[\^2\]: Nobody marks this\./)
  expect(await v.page.locator('.de-page-notes').count()).toBe(0)
})

test('printed, each note is once at the foot of its page', async () => {
  const v = await open(LONG.replace('Last.', 'Last.[^x]'))
  await notesShown(v)
  await v.page.evaluate(() => {
    new MutationObserver((list) => {
      for (const m of list)
        for (const n of m.addedNodes)
          if (n instanceof HTMLIFrameElement) {
            const w = n.contentWindow as Window & typeof globalThis
            w.print = () => {
              const pages = [...w.document.querySelectorAll('.de-print-page')].map((x) => x.textContent!)
              const on = (t: string) => pages.flatMap((x, i) => (x.includes(t) ? [i === pages.length - 1 ? 'last' : i] : []))
              ;(window as unknown as { __printed: unknown }).__printed = [on('note of the first.'), on('note of the last.'), w.document.body.textContent!.split('note of the first.').length - 1]
              w.dispatchEvent(new w.Event('afterprint'))
            }
            w.document.execCommand = () => false
          }
    }).observe(document.body, { childList: true, subtree: true })
  })
  await v.menu('Print')
  await v.page.waitForFunction(() => (window as unknown as { __printed?: unknown }).__printed, null, { timeout: 30_000 })
  expect(await v.page.evaluate(() => (window as unknown as { __printed: unknown }).__printed)).toEqual([[0], ['last'], 1])
  expect(v.errors).toEqual([])
})

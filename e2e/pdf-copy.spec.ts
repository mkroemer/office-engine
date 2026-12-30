/** What is copied of a PDF file whose pages are not all in the DOM (#697). */
import { describe, expect, test } from 'bun:test'
import { linesPdf } from '../test/pdf-builder'
import { useBrowser, viewer, type Viewer } from './harness'
import { serve, type Served } from './pdf-server'

useBrowser()

const all = (n: number) => Array.from({ length: n }, (_, i) => `First line of page ${i + 1}\nLast line of page ${i + 1}`).join('\n\n')

async function open(pages: number, pad = 0, served: Served = { bytes: linesPdf(pages, pad), mode: 'ok', asked: 0 }) {
  const v = await viewer({ src: 'gen/lines.pdf', controller: 1 }, { setup: (v) => serve(v, served) })
  await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
  return v
}
const mod = process.platform === 'darwin' ? 'Meta' : 'Control'
const clip = (v: Viewer) => v.page.evaluate(() => navigator.clipboard.readText())
const empty = (v: Viewer) => v.page.evaluate(() => navigator.clipboard.writeText('before'))
/** the clipboard once it holds what was copied */
async function copied(v: Viewer) {
  for (const until = Date.now() + 20_000; ; await v.page.waitForTimeout(100)) {
    const got = await clip(v)
    if (got !== 'before' || Date.now() > until) return got
  }
}
async function copy(v: Viewer) {
  await empty(v)
  await v.page.keyboard.press(`${mod}+c`)
  return copied(v)
}
const span = (v: Viewer, n: number, words: string) => v.page.locator(`.de-pdf-page[data-page="${n}"] .textLayer span`, { hasText: words }).first()

describe('copying a PDF file (#697)', () => {
  test('select all, then copy: the text of every page, an empty line between two', async () => {
    const v = await open(30)
    await span(v, 1, 'First line').click()
    await v.page.keyboard.press(`${mod}+a`)
    expect(await copy(v)).toBe(all(30))
    // scrolled far after selecting: still all of it, and the pages shown are selected
    await v.page.evaluate(() => window.__ctl.gotoPage(20))
    await span(v, 20, 'First line').waitFor()
    expect(await v.page.evaluate(() => getSelection()!.toString())).toContain('First line of page 20')
    expect(await copy(v)).toBe(all(30))
    expect(v.errors).toEqual([])
  })

  test('a selection by hand from one page to the next has the line break', async () => {
    const v = await open(3)
    await v.page.evaluate(() => window.__ctl.setZoom(0.5))
    await v.page.waitForTimeout(500)
    const from = (await span(v, 1, 'Last line').boundingBox())!
    const to = (await span(v, 2, 'First line').boundingBox())!
    await v.page.mouse.move(from.x + 1, from.y + from.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(to.x + to.width + 30, to.y + to.height / 2, { steps: 12 })
    await v.page.mouse.up()
    expect(await copy(v)).toBe('Last line of page 1\n\nFirst line of page 2')
  })

  test('a selection across pages that are not in the DOM holds them all', async () => {
    const v = await open(30)
    const start = await span(v, 1, 'Last line').elementHandle()
    await v.page.evaluate((el) => getSelection()!.setBaseAndExtent(el!.firstChild!, 0, el!.firstChild!, 4), start)
    await v.page.waitForTimeout(100)
    await v.page.evaluate(() => window.__ctl.gotoPage(20))
    await span(v, 20, 'First line').waitFor()
    // (the reader's Shift+click on the far page)
    const end = (await span(v, 20, 'First line').boundingBox())!
    await v.page.keyboard.down('Shift')
    await v.page.mouse.click(end.x + end.width - 1, end.y + end.height / 2)
    await v.page.keyboard.up('Shift')
    const got = await copy(v)
    expect(got.startsWith('Last line of page 1\n\nFirst line of page 2\n')).toBe(true)
    expect(got).toContain('Last line of page 11\n\nFirst line of page 12')
    expect(got.endsWith('Last line of page 19\n\nFirst line of page 20')).toBe(true)
  })

  test('"select all" made smaller with Shift: what is copied is what is selected', async () => {
    const v = await open(30)
    await span(v, 1, 'First line').click()
    await v.page.keyboard.press(`${mod}+a`)
    await v.page.evaluate(() => window.__ctl.gotoPage(20))
    await span(v, 20, 'First line').waitFor()
    // a Shift+click on page 20: which end it moves is the browser's way (on macOS the nearer one)
    const at = (await span(v, 20, 'First line').boundingBox())!
    await v.page.keyboard.down('Shift')
    await v.page.mouse.click(at.x + at.width - 1, at.y + at.height / 2)
    await v.page.keyboard.up('Shift')
    const fromStart = await v.page.evaluate(() => document.querySelector('.de-pdf-pages')!.firstElementChild!.contains(getSelection()!.getRangeAt(0).startContainer))
    const after = Array.from({ length: 10 }, (_, i) => `First line of page ${21 + i}\nLast line of page ${21 + i}`)
    const want = fromStart ? `${all(19)}\n\nFirst line of page 20` : ['Last line of page 20', ...after].join('\n\n')
    expect(await copy(v)).toBe(want)
    // and from there scrolled away
    await v.page.evaluate(() => window.__ctl.gotoPage(5))
    await span(v, 5, 'First line').waitFor()
    expect(await copy(v)).toBe(want)
  })

  test('"select all" made smaller from either end, and scrolled: the same', async () => {
    const v = await open(30)
    for (const end of ['end', 'start'] as const) {
      await span(v, 1, 'First line').click()
      await v.page.keyboard.press(`${mod}+a`)
      await v.page.evaluate(() => window.__ctl.gotoPage(20))
      await span(v, 20, 'First line').waitFor()
      // the end that moves is put in the first line of page 20, as a Shift+click would
      await v.page.evaluate((end) => {
        const pages = document.querySelector('.de-pdf-pages')!
        const line = document.querySelector('.de-pdf-page[data-page="20"] .textLayer span')!.firstChild!
        // (the other stays where "select all" put it)
        if (end === 'end') getSelection()!.setBaseAndExtent(pages.firstElementChild!.firstChild!, 0, line, line.textContent!.length)
        else getSelection()!.setBaseAndExtent(pages.lastElementChild!.firstChild!, 1, line, 0)
      }, end)
      const rest = Array.from({ length: 11 }, (_, i) => `First line of page ${20 + i}\nLast line of page ${20 + i}`)
      const want = end === 'end' ? `${all(19)}\n\nFirst line of page 20` : rest.join('\n\n')
      expect(await copy(v)).toBe(want)
      await v.page.evaluate(() => window.__ctl.gotoPage(5))
      await span(v, 5, 'First line').waitFor()
      expect(await copy(v)).toBe(want)
      // a character from the keyboard
      await v.page.keyboard.press('Shift+ArrowLeft')
      const less = await copy(v)
      // (at the start, a character more: the selection grows that way)
      if (end === 'end') expect(less).toBe(want.slice(0, -1))
      else expect(less.endsWith(want)).toBe(true)
      await v.page.evaluate(() => window.__ctl.gotoPage(1))
      await span(v, 1, 'First line').waitFor()
    }
  })

  test('an end in a page’s box but not in its text takes that much of it', async () => {
    const v = await open(3)
    await v.page.evaluate(() => window.__ctl.setZoom(0.5))
    await v.page.waitForTimeout(500)
    for (const [offset, want] of [
      [0, 'Last line of page 1'],
      [2, 'Last line of page 1\n\nFirst line of page 2\nLast line of page 2'],
    ] as const) {
      await v.page.evaluate((offset) => {
        const from = [...document.querySelectorAll('.de-pdf-page[data-page="1"] .textLayer span')].find((s) => s.textContent!.startsWith('Last'))!
        // before the text layer of page 2 (its canvas only), and after it
        getSelection()!.setBaseAndExtent(from.firstChild!, 0, document.querySelector('.de-pdf-page[data-page="2"]')!, offset)
      }, offset)
      expect(await copy(v)).toBe(want)
    }
  })

  for (const [name, second] of [
    ['has only a drawing', ''],
    ['is not drawn yet', undefined],
  ] as const)
    test(`an end the reader puts before a page that ${name} stays there`, async () => {
      // (no text after it in the DOM, which is not the file's end)
      const served: Served = { bytes: linesPdf(10, second === undefined ? 300_000 : 0, second), mode: 'ok', asked: 0 }
      if (second === undefined) served.only = { from: 400_000, to: 200_000 }
      if (second === undefined) served.mode = 'drop'
      const v = await viewer({ src: 'gen/lines.pdf', controller: 1 }, { setup: (v) => serve(v, served) })
      await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
      await span(v, 1, 'First line').click()
      await v.page.keyboard.press(`${mod}+a`)
      const at = (await span(v, 1, 'Last line').boundingBox())!
      await v.page.locator('.de-pdf').evaluate((el, y) => (el.scrollTop += y), at.y - 500)
      const line = (await span(v, 1, 'Last line').boundingBox())!
      expect(await v.page.locator('.de-pdf-page[data-page="2"]').count()).toBe(1)
      expect(await v.page.locator('.de-pdf-page[data-page="2"] .textLayer span').count()).toBe(0)
      await v.page.keyboard.down('Shift')
      await v.page.mouse.click(line.x + line.width - 1, line.y + line.height / 2)
      await v.page.keyboard.up('Shift')
      // which end that click moved is the browser's way: what is copied is what is selected, either way
      const fromStart = await v.page.evaluate(() => document.querySelector('.de-pdf-pages')!.firstElementChild!.contains(getSelection()!.getRangeAt(0).startContainer))
      if (fromStart) expect(await copy(v)).toBe(all(1))
      // the same end put there by hand, on any system
      await v.page.evaluate(() => {
        const pages = document.querySelector('.de-pdf-pages')!
        const last = [...pages.querySelectorAll('.de-pdf-page[data-page="1"] .textLayer span')].at(-1)!.firstChild!
        getSelection()!.setBaseAndExtent(pages.firstElementChild!.firstChild!, 0, last, last.textContent!.length)
      })
      expect(await copy(v)).toBe(all(1))
      // and moved by the keyboard: a character less
      await v.page.keyboard.press('Shift+ArrowLeft')
      expect(await copy(v)).toBe(all(1).slice(0, -1))
    })

  test('a press in a margin near the file’s start or end does not take a selection to it', async () => {
    const v = await open(3)
    await v.page.evaluate(() => window.__ctl.setZoom(0.5))
    await v.page.waitForTimeout(500)
    const box = (await v.page.locator('.de-pdf').boundingBox())!
    const line = (await span(v, 2, 'First line').boundingBox())!
    for (const y of [2, 16, box.height / 3, box.height - 3]) {
      await v.page.evaluate(() => getSelection()!.removeAllRanges())
      await v.page.mouse.move(box.x + 3, box.y + y)
      await v.page.mouse.down()
      await v.page.mouse.move(line.x + 20, line.y + line.height / 2, { steps: 6 })
      await v.page.mouse.up()
      expect(await v.page.evaluate(() => [getSelection()!.anchorNode, getSelection()!.focusNode].some((n) => n?.parentElement?.className === 'de-pdf-edge'))).toBe(false)
    }
  })

  test('the nodes "select all" ends in are not seen, said or copied', async () => {
    const v = await open(3)
    const edges = v.page.locator('.de-pdf-edge')
    expect(await edges.count()).toBe(2)
    expect(await edges.evaluateAll((all) => all.map((e) => [e.getAttribute('aria-hidden'), e.getBoundingClientRect().width, getComputedStyle(e).position]))).toEqual([
      ['true', 1, 'absolute'],
      ['true', 1, 'absolute'],
    ])
    await span(v, 1, 'First line').click()
    await v.page.keyboard.press(`${mod}+a`)
    expect(await copy(v)).toBe(all(3))
  })

  test('one page’s selection is the browser’s own; a field’s is its own', async () => {
    const v = await open(3)
    await span(v, 1, 'First line').click({ clickCount: 3 })
    expect((await copy(v)).trim()).toBe('First line of page 1')
    await v.page.evaluate(() => {
      const input = Object.assign(document.createElement('input'), { value: 'typed here' })
      document.querySelector('.de-pdf')!.append(input)
      input.select()
    })
    expect(await copy(v)).toBe('typed here')
  })

  test('pages not read yet: copied when they are; a part that does not come: nothing is copied, and said', async () => {
    const served: Served = { bytes: linesPdf(150, 25_000), mode: 'ok', asked: 0 }
    const v = await viewer({ src: 'gen/lines.pdf', controller: 1 }, { setup: (v) => serve(v, served) })
    await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
    served.mode = 'drop'
    await span(v, 1, 'First line').click()
    await v.page.keyboard.press(`${mod}+a`)
    await empty(v)
    await v.page.keyboard.press(`${mod}+c`)
    await v.page.locator('.de-toast', { hasText: 'Nothing was copied.' }).waitFor({ timeout: 25_000 })
    expect(await clip(v)).toBe('before')
    served.mode = 'ok'
    await v.page.keyboard.press(`${mod}+c`)
    expect(await copied(v)).toBe(all(150))
  })

  test('without the asynchronous clipboard: said, and copied on the next try', async () => {
    const served: Served = { bytes: linesPdf(150, 25_000), mode: 'ok', asked: 0 }
    const v = await viewer({ src: 'gen/lines.pdf', controller: 1 }, { setup: async (v) => (await serve(v, served), await v.page.addInitScript(() => Object.defineProperty(window, 'ClipboardItem', { value: undefined }))) })
    await v.page.evaluate(() => {
      document.addEventListener('copy', (e) => ((window as unknown as { got: string }).got = e.clipboardData!.getData('text/plain')))
    })
    await span(v, 1, 'First line').click()
    await v.page.keyboard.press(`${mod}+a`)
    await v.page.keyboard.press(`${mod}+c`)
    await v.page.locator('.de-toast', { hasText: 'The text is ready: copy again.' }).waitFor({ timeout: 25_000 })
    await v.page.keyboard.press(`${mod}+c`)
    await v.page.waitForFunction((want) => (window as unknown as { got: string }).got === want, all(150))
  })
})

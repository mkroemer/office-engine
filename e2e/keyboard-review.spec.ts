/** #370, #375 under review: every part is left again, popups give the focus back, the menu fits the window */
import { describe, expect, test } from 'bun:test'
import { useBrowser, viewer, type Params, type Viewer } from './harness'

useBrowser()

const PARTS = ['.de-bar', '.de-ebar-host', '.de-outline', '.de-src-pane', '.de-find', '.de-cm-panel', '.de-zoom', '.de-tab-bar', '.de-main']
/** the narrowest part of the viewer that has the focus */
const part = (v: Viewer) => v.page.evaluate((parts) => parts.find((p) => document.activeElement?.closest(p)) ?? 'none', PARTS)
const press = async (v: Viewer, ...keys: string[]) => {
  for (const k of keys) {
    await v.page.keyboard.press(k)
    await v.page.waitForTimeout(60)
  }
}
const svg = `data:image/svg+xml,${encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" width="80" height="60"><rect width="80" height="60" fill="red"/></svg>')}`

describe('F6 goes round the viewer from every part (#370)', () => {
  const files: [string, Params][] = [
    ['a document', { src: 'samples/sample.docx', editable: true, comments: 1 }],
    ['a sheet', { src: 'samples/sample.xlsx', editable: true }],
    ['slides', { src: 'samples/sample.pptx', editable: true }],
    ['a CSV', { src: `data:text/csv,${encodeURIComponent('a,b\n1,2\n')}`, name: 'a.csv', editable: true }],
    ['a picture', { src: svg, name: 'a.svg' }],
  ]
  for (const [what, params] of files)
    test(what, async () => {
      const v = await viewer(params, { wait: false })
      await v.page.locator('.de-main :is(.de-pages, .de-grid, .de-slide-inner, .de-picture img)').first().waitFor()
      // (a picture has no zoom of its own)
      if (what !== 'a picture') await v.page.locator('.de-zoom').waitFor()
      await v.page.locator('.de-bar button').first().focus()
      for (const key of ['F6', 'Shift+F6']) {
        // a round: the parts in the order F6 takes them, until the first comes again
        const round = [await part(v)]
        for (let i = 0; i < 12; i++) {
          await press(v, key)
          const now = await part(v)
          expect([key, round, now === round.at(-1)]).toEqual([key, round, false])
          if (now === round[0]) break
          round.push(now)
        }
        expect(await part(v)).toBe(round[0])
        expect(round).not.toContain('none')
        expect(round).toContain('.de-main')
        expect(new Set(round).size).toBe(round.length)
        // and from each of them one step leads on
        for (const from of round) {
          for (let i = 0; i < 12 && (await part(v)) !== from; i++) await press(v, 'F6')
          await press(v, key)
          expect([key, from, await part(v)]).not.toEqual([key, from, from])
        }
        await v.page.locator('.de-bar button').first().focus()
      }
      expect(v.errors).toEqual([])
    })

  test('a key an input method composes with is left to it', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true })
    await v.selectText('Quarterly Report', 'end')
    const used = await v.page.evaluate(() => !document.activeElement!.dispatchEvent(new KeyboardEvent('keydown', { key: 'F6', isComposing: true, bubbles: true, cancelable: true })))
    expect(used).toBe(false)
    expect(await part(v)).toBe('.de-main')
  })
})

describe('the way out and the way back', () => {
  test('a press of the pointer in the toolbar takes the armed Escape back', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.page.locator('.de-grid').focus()
    await press(v, 'ArrowDown', 'Escape')
    await v.page.locator('.de-ebar button[aria-label^="Bold"]').click()
    await press(v, 'Tab')
    expect(await part(v)).toBe('.de-main')
    expect(await v.page.locator('.de-fx-ref').innerText()).toBe('B2')
  })

  test('Markdown with its source beside it: Escape from the toolbar goes back to the source', async () => {
    const v = await viewer({ src: 'samples/sample.md', editable: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.page.locator('[data-testid=de-code-toggle]').click()
    await v.page.locator('[data-testid=de-source-input]').click()
    await press(v, 'Alt+F10')
    // (the toolbar has nothing for the source: the title bar)
    expect(['.de-bar', '.de-ebar-host']).toContain(await part(v))
    await press(v, 'Escape')
    expect(await v.page.evaluate(() => document.activeElement?.getAttribute('data-testid'))).toBe('de-source-input')
  })

  test('a host’s control that writes its own tabindex is left alone', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true })
    await v.page.locator('.de-ebar').waitFor()
    const writes = await v.page.evaluate(async () => {
      const x = [...document.querySelectorAll<HTMLButtonElement>('.de-ebar button:not(:disabled)')].at(-2)!
      let writes = 0
      const seen = new MutationObserver((all) => {
        writes += all.length
        if (x.tabIndex !== 0) x.tabIndex = 0
      })
      seen.observe(x, { attributes: true, attributeFilter: ['tabindex'] })
      x.tabIndex = 0
      await new Promise((r) => setTimeout(r, 600))
      return writes
    })
    expect(writes).toBeLessThan(6)
  })
})

describe('the context menu', () => {
  for (const file of ['sample.docx', 'sample.xlsx'])
    test(`opened by the keyboard under StrictMode it stays: ${file}`, async () => {
      const v = await viewer({ src: `samples/${file}`, editable: true, strict: 1 } as Params)
      await v.page.locator('.de-ebar').waitFor()
      if (file.endsWith('docx')) await v.selectText('Quarterly Report', 'end')
      else await v.page.locator('.de-grid').focus()
      await press(v, 'ContextMenu')
      await v.page.waitForTimeout(300)
      expect(await v.page.locator('.de-ctx').count()).toBe(1)
      expect(await v.page.evaluate(() => !!document.activeElement?.closest('.de-ctx'))).toBe(true)
      await press(v, 'Escape')
      expect(await v.page.locator('.de-ctx').count()).toBe(0)
      expect(await part(v)).toBe('.de-main')
      expect(v.errors).toEqual([])
    })

  test('in a low window it scrolls: the last item is reached, seen and runs; the wheel stays in it', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true }, { viewport: { width: 1280, height: 720 } })
    await v.page.locator('.de-ebar').waitFor()
    await v.page.locator('.de-grid').click({ position: { x: 150, y: 80 } })
    await press(v, 'ContextMenu')
    const menu = v.page.locator('.de-ctx').first()
    await menu.waitFor()
    const box = (await menu.boundingBox())!
    expect(box.y + box.height).toBeLessThanOrEqual(720)
    expect(await menu.evaluate((e) => e.scrollHeight > e.clientHeight)).toBe(true)
    await press(v, 'End')
    const inside = () =>
      v.page.evaluate(() => {
        const r = document.activeElement!.getBoundingClientRect()
        const m = document.activeElement!.closest('.de-ctx')!.getBoundingClientRect()
        return r.top >= m.top && r.bottom <= m.bottom && r.bottom <= innerHeight
      })
    expect(await inside()).toBe(true)
    await press(v, 'Home', 'ArrowUp')
    expect(await inside()).toBe(true)
    // a submenu of the scrolled menu opens beside its row, all of it drawn
    for (let i = 0; i < 40 && !(await v.page.evaluate(() => document.activeElement?.getAttribute('aria-haspopup') === 'menu')); i++) await press(v, 'ArrowUp')
    if (await v.page.evaluate(() => document.activeElement?.getAttribute('aria-haspopup') === 'menu')) {
      const row = (await v.page.locator(':focus').boundingBox())!
      await press(v, 'ArrowRight')
      const sub = v.page.locator('.de-ctx-sub')
      await sub.waitFor()
      const s = (await sub.boundingBox())!
      expect(s.y).toBeLessThanOrEqual(row.y + row.height)
      expect(s.y + s.height).toBeGreaterThanOrEqual(row.y)
      expect(await sub.evaluate((e) => {
        const r = e.getBoundingClientRect()
        return e.contains(document.elementFromPoint(r.left + r.width / 2, r.top + 12))
      })).toBe(true)
      await press(v, 'ArrowLeft')
    }
    // the wheel over it scrolls it, and past its end nothing else
    await v.page.mouse.move(box.x + 60, box.y + box.height / 2)
    await v.page.mouse.wheel(0, 5000)
    await v.page.mouse.wheel(0, 5000)
    await v.page.waitForTimeout(200)
    expect(await menu.count()).toBe(1)
    expect(await v.page.evaluate(() => [scrollY, document.querySelector('.de-grid')!.scrollTop])).toEqual([0, 0])
    await press(v, 'End', 'Enter')
    await v.page.waitForTimeout(200)
    expect(await v.page.locator('.de-ctx').count()).toBe(0)
    expect(v.errors).toEqual([])
  })
})

import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, PNG, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async () => {
  const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  return v
}

/** the saved presentation: slide count, hidden flags and a slide model reader */
async function saved(v: Viewer) {
  const { engine, info } = await openFile((await v.save()).bytes)
  return { meta: info.pptx!, slide: (i: number): Promise<any> => engine.call('pptx.slide', [i]) }
}

const slide1 = (v: Viewer) => v.page.locator('.de-slide-frame').first()
const els = (v: Viewer) => slide1(v).locator('[data-top]')

/** starts text editing in the first slide's text containing `text` and selects all of it */
async function editText(v: Viewer, text: string) {
  await slide1(v).getByText(text).first().click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('ControlOrMeta+a')
}

const stopEditing = (v: Viewer) => v.page.keyboard.press('Escape')

describe('pptx editing', () => {
  test('edit text in a shape and save', async () => {
    const v = await open()
    await editText(v, 'office-engine')
    await v.page.keyboard.type('Quarterly deck')
    await stopEditing(v)
    await v.page.waitForTimeout(300)
    expect(await slide1(v).innerText()).toContain('Quarterly deck')
    expect((await v.events('dirty')).at(-1)?.dirty).toBe(true)
    const s = await saved(v)
    expect(JSON.stringify((await s.slide(0)).els)).toContain('Quarterly deck')
    expect(v.errors).toEqual([])
  })

  test('text formatting: bold, color, size', async () => {
    const v = await open()
    await editText(v, 'office-engine')
    await v.btn('Bold').click()
    await v.btn('Text color').click()
    await v.page.locator('.de-tb-pop .de-tb-grid button[title="#ff0000"]').click()
    await v.btn('Increase font size').click()
    await stopEditing(v)
    await v.page.waitForTimeout(300)
    const s = await saved(v)
    const runs = (await s.slide(0)).els.flatMap((e: any) => e.text?.paras ?? []).flatMap((p: any) => p.runs)
    const r = runs.find((x: any) => x.text === 'office-engine')
    expect(r.b).toBe(true)
    expect(r.color).toBe('#ff0000')
  })

  test('insert, move, fill and delete a shape; undo', async () => {
    const v = await open()
    const n = await els(v).count()
    await v.pick('Insert', 'Rectangle')
    await v.page.waitForFunction(([sel, k]) => document.querySelectorAll(sel as string).length > (k as number), ['.de-slide-frame:first-child [data-top]', n] as const).catch(() => {})
    expect(await els(v).count()).toBe(n + 1)

    // the new shape is selected: arrow keys nudge it
    const x0 = (await v.page.locator('.de-shape-sel').boundingBox())!.x
    await v.page.keyboard.press('ArrowRight')
    await v.page.keyboard.press('ArrowRight')
    await v.page.waitForTimeout(300)
    expect((await v.page.locator('.de-shape-sel').boundingBox())!.x).toBeGreaterThan(x0)
    await v.btn('Fill color').click()
    await v.page.locator('.de-tb-pop .de-tb-grid button[title="#00ff00"]').click()
    await v.page.waitForTimeout(300)
    const s1 = await saved(v)
    expect(s1.meta.count).toBe(5)
    expect((await s1.slide(0)).els.some((e: any) => e.geom === 'rect' && e.fill?.c === '#00ff00')).toBe(true)

    // Save left the shape selected
    await v.btn('Delete').waitFor()
    await v.btn('Delete').click()
    await v.page.waitForTimeout(300)
    expect(await els(v).count()).toBe(n)
    await v.btn('Undo').click()
    await v.page.waitForTimeout(300)
    expect(await els(v).count()).toBe(n + 1)
  })

  test('arrange, rotate, duplicate', async () => {
    const v = await open()
    const n = await els(v).count()
    await v.pick('Insert', 'Ellipse')
    await v.page.waitForTimeout(300)
    await v.pick('Rotate', 'Rotate 90° clockwise')
    await v.pick('Arrange', 'Send to back')
    await v.page.keyboard.press('ControlOrMeta+d')
    await v.page.waitForTimeout(300)
    expect(await els(v).count()).toBe(n + 2)
    const s = await saved(v)
    const ellipses = (await s.slide(0)).els.filter((e: any) => e.geom === 'ellipse')
    expect(ellipses.length).toBeGreaterThanOrEqual(2)
    expect(ellipses.some((e: any) => e.box.rot === 90)).toBe(true)
  })

  test('insert a text box and an image', async () => {
    const v = await open()
    const n = await els(v).count()
    await v.pick('Insert', 'Text box')
    await v.page.waitForTimeout(300)
    await v.page.keyboard.type('Hello box')
    await stopEditing(v)
    await v.page.keyboard.press('Escape')
    await v.chooseFile(() => v.pick('Insert', 'Image…'), { name: 'dot.png', mimeType: 'image/png', buffer: PNG })
    await v.page.waitForTimeout(600)
    expect(await els(v).count()).toBe(n + 2)
    const s = await saved(v)
    const slide = await s.slide(0)
    expect(slide.els.some((e: any) => e.t === 'pic')).toBe(true)
  })

  test('slides: new, duplicate, hide, move, delete', async () => {
    const v = await open()
    const status = () => v.page.locator('.de-bar').innerText()
    await v.pick('Slide', 'New slide')
    await v.page.waitForFunction(() => /of 6/.test(document.querySelector('.de-bar')?.textContent ?? ''))
    await v.pick('Slide', 'Duplicate slide')
    await v.page.waitForFunction(() => /of 7/.test(document.querySelector('.de-bar')?.textContent ?? ''))
    await v.pick('Slide', 'Hide / show slide')
    await v.page.waitForTimeout(300)
    let s = await saved(v)
    expect(s.meta.count).toBe(7)
    // hidden flags live in the slides (the presentation list is read lazily)
    const hidden = await Promise.all(s.meta.slides.map(async (x) => (await s.slide(x.index)).hidden))
    expect(hidden.filter(Boolean).length).toBe(1)
    await v.pick('Slide', 'Delete slide')
    await v.page.waitForFunction(() => /of 6/.test(document.querySelector('.de-bar')?.textContent ?? ''))
    await v.page.locator('.de-thumb').nth(0).click()
    await v.pick('Slide', 'Move slide down')
    await v.page.waitForTimeout(300)
    s = await saved(v)
    expect(s.meta.count).toBe(6)
    // the title slide moved to position 2
    expect(JSON.stringify((await s.slide(1)).els)).toContain('office-engine')
    expect(await status()).toContain('of 6')
  })

  test('slide background', async () => {
    const v = await open()
    await v.page.keyboard.press('Escape')
    await v.btn('Slide background').click()
    await v.page.locator('.de-tb-pop .de-tb-grid button[title="#cfe2f3"]').click()
    await v.page.waitForTimeout(300)
    const s = await saved(v)
    expect((await s.slide(0)).bg).toEqual({ t: 'solid', c: '#cfe2f3' })
  })

  test('present from the beginning', async () => {
    const v = await open()
    await v.page.locator('.de-thumb').nth(3).click()
    await v.pick('Present', 'From beginning')
    await v.page.locator('.de-present').waitFor()
    expect(await v.page.locator('.de-present-n').innerText()).toMatch(/^1\s*\/\s*5$/)
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-present').waitFor({ state: 'detached' })
  })

  test('presenting stays full screen when the viewer re-renders', async () => {
    const v = await open()
    await v.pick('Present', 'From beginning')
    await v.page.waitForFunction(() => document.fullscreenElement?.classList.contains('de-present'))
    // entering full screen resizes the window (headless: screen = viewport, so shrink the viewer instead)
    await v.page.evaluate(() => {
      ;(document.querySelector('.de-scroll') as HTMLElement).style.maxWidth = '600px'
    })
    await v.page.waitForTimeout(300)
    await v.page.locator('.de-present').click()
    await v.page.waitForTimeout(500)
    expect(await v.page.evaluate(() => document.fullscreenElement?.className)).toBe('de-present')
    expect(await v.page.locator('.de-present-n').innerText()).toMatch(/^2\s*\//)
  })

  describe('F5 and Shift+F5', () => {
    /** slide 3 current, and a record of whether the page's F5 was taken from the browser */
    const atSlide3 = async () => {
      const v = await open()
      await v.page.evaluate(() => {
        ;(window as any).f5 = []
        window.addEventListener('keydown', (e) => e.key === 'F5' && (window as any).f5.push(e.defaultPrevented))
      })
      await v.page.locator('.de-thumb').nth(2).click()
      await v.page.waitForFunction(() => document.querySelector('.de-bar')?.textContent?.includes('Slide 3 of 5'))
      return v
    }
    /** presses `key`, and tells the slide the show starts at; the show is closed again */
    const startsAt = async (v: Viewer, key: string) => {
      await v.page.keyboard.press(key)
      await v.page.locator('.de-present').waitFor({ timeout: 5000 })
      const n = (await v.page.locator('.de-present-n').innerText()).replace(/\s/g, '')
      await v.page.keyboard.press('Escape')
      await v.page.locator('.de-present').waitFor({ state: 'detached' })
      return n
    }
    const taken = (v: Viewer) => v.page.evaluate(() => (window as any).f5)

    test('F5 starts at the first slide, also again after a show', async () => {
      const v = await atSlide3()
      expect(await startsAt(v, 'F5')).toBe('1/5')
      expect(await startsAt(v, 'F5')).toBe('1/5')
      expect(await taken(v)).toEqual([true, true])
    })

    test('Shift+F5 starts at the current slide', async () => {
      const v = await atSlide3()
      expect(await startsAt(v, 'Shift+F5')).toBe('3/5')
    })

    test('F5 while typing in a text box starts the show and keeps the text', async () => {
      const v = await atSlide3()
      await v.page.locator('.de-slide-frame[data-slide="3"]').getByText('A free text box').first().click()
      await v.page.locator('.de-txt-edit').waitFor()
      await v.page.keyboard.press('ControlOrMeta+a')
      await v.page.keyboard.type('Typed before the show')
      expect(await startsAt(v, 'F5')).toBe('1/5')
      expect(await taken(v)).toEqual([true])
      expect(await v.page.locator('.de-slide-frame[data-slide="3"]').innerText()).toContain('Typed before the show')
      expect(JSON.stringify((await (await saved(v)).slide(2)).els)).toContain('Typed before the show')
      expect(v.errors).toEqual([])
    })

    test('F5 with a toolbar button focused starts the show', async () => {
      const v = await atSlide3()
      await v.btn('Slide background').focus()
      expect(await startsAt(v, 'F5')).toBe('1/5')
      expect(await taken(v)).toEqual([true])
    })

    test('Ctrl+F5 is left to the browser, and F5 in a dialog starts no show over it', async () => {
      const v = await atSlide3()
      // (sent as an event: the real Ctrl+F5 would reload the page of the test)
      const left = await v.page.evaluate(() => {
        const e = new KeyboardEvent('keydown', { key: 'F5', ctrlKey: true, bubbles: true, cancelable: true })
        document.querySelector('.de-scroll')!.dispatchEvent(e)
        return !e.defaultPrevented
      })
      expect(left).toBe(true)
      expect(await v.page.locator('.de-present').count()).toBe(0)
      await v.menu('Document details')
      await v.page.getByRole('dialog').waitFor()
      await v.page.keyboard.press('F5')
      await v.page.waitForTimeout(300)
      expect(await v.page.locator('.de-present').count()).toBe(0)
      expect(await v.page.getByRole('dialog').count()).toBe(1)
      // (Ctrl+F5 left alone, F5 in the dialog taken from the browser: no reload over unsaved work)
      expect(await taken(v)).toEqual([false, true])
    })
  })
})

describe('pptx thumbnails', () => {
  test('a long deck: the thumbnail panel renders the slides it is scrolled to', async () => {
    const v = await viewer({ src: 'samples/large-deck.pptx' })
    const panel = v.page.locator('.de-thumbs')
    await panel.waitFor()
    const num = (n: number) => v.page.locator('.de-thumb-n', { hasText: new RegExp(`^${n}$`) })
    await num(1).waitFor()
    // the panel is mounted after the first render (it needs the root width): scrolling it must still move the window
    await panel.evaluate((el) => {
      el.scrollTop = el.scrollHeight
    })
    await num(305).waitFor({ timeout: 10_000 })
    expect(await num(1).count()).toBe(0)
    await panel.evaluate((el) => {
      el.scrollTop = el.scrollHeight / 2
    })
    await num(153).waitFor({ timeout: 10_000 })
    expect(v.errors).toEqual([])
  })
})

describe('pptx "Number slides from"', () => {
  test('the thumbnails, the outline and the status line count from the first number', async () => {
    const z = unzipSync(readFileSync('playground/public/samples/sample.pptx'))
    z['ppt/presentation.xml'] = strToU8(strFromU8(z['ppt/presentation.xml']).replace('<p:presentation ', '<p:presentation firstSlideNum="5" '))
    const deck = Buffer.from(zipSync(z))
    const v = await viewer({ src: 'gen/deck.pptx' }, { setup: (x) => x.ctx.route('**/gen/deck.pptx', (r) => r.fulfill({ body: deck, contentType: 'application/octet-stream' })) })
    const numbers = v.page.locator('.de-thumb-n')
    await numbers.first().waitFor()
    const shown = await numbers.allInnerTexts()
    expect(shown.slice(0, 2)).toEqual(['5', '6'])
    expect(await v.status()).toContain(`Slide 5 of ${4 + shown.length}`)
    await v.page.locator('.de-scroll').press('End')
    await v.page.waitForFunction((n) => document.querySelector('.de-bar')?.textContent?.includes(`Slide ${n} of ${n}`), 4 + shown.length)
    expect(v.errors).toEqual([])
  })
})

describe('pptx keyboard focus', () => {
  test('the slides have the focus on load; Ctrl/⌘+A selects the slides, not the viewer', async () => {
    const v = await viewer({ src: 'samples/sample.pptx' })
    expect(await v.page.evaluate(() => document.activeElement?.className)).toBe('de-scroll')
    await v.page.keyboard.press('ControlOrMeta+a')
    const text = await v.page.evaluate(() => getSelection()!.toString())
    expect(text).toContain('office-engine')
    expect(text).not.toContain('Slide 1 of')
    expect(v.errors).toEqual([])
  })
})

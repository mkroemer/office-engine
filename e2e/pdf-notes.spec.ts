/** The notes of a PDF file: sticky notes and the text of highlights, drawings, stamps (#392) */
import { describe, expect, test } from 'bun:test'
import { notedPdf } from '../test/pdf-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const highlight = (more = '') => `<< /Type /Annot /Subtype /Highlight /Rect [100 695 220 720] /QuadPoints [100 720 220 720 100 695 220 695] /C [1 1 0] ${more} >>`
const sticky = (more = '') => `<< /Type /Annot /Subtype /Text /Rect [300 640 320 660] ${more} >>`

const open = (body: Uint8Array, params: Record<string, unknown> = {}, viewport = { width: 1000, height: 900 }) =>
  viewer({ src: 'gen/notes.pdf', name: 'notes.pdf', controller: 1, ...params }, { viewport, setup: (v) => v.ctx.route('**/gen/*', (r) => r.fulfill({ body: Buffer.from(body) })) })
const marks = (v: Viewer, page = 1) => v.page.locator(`.de-pdf-page[data-page="${page}"] .de-pdf-note`)
const card = (v: Viewer) => v.page.locator('.de-pdf-card')
const middle = async (v: Viewer, sel: string) => {
  const b = (await v.page.locator(sel).first().boundingBox())!
  return { x: b.x + b.width / 2, y: b.y + b.height / 2 }
}
/** where a point of the page (points from its bottom left) is on the screen */
const at = async (v: Viewer, x: number, y: number) => {
  const b = (await v.page.locator('.de-pdf-page').first().boundingBox())!
  return { x: b.x + (x / 595) * b.width, y: b.y + ((842 - y) / 842) * b.height }
}

describe('the notes of a PDF file (#392)', () => {
  test('a sticky note without a picture of its own has a mark, and a highlight too: each opens its text', async () => {
    const v = await open(notedPdf([[highlight('/Contents (Which May?) /T (Ann) /M (D:20260504101500Z)'), sticky('/Contents (See the contract\rand the letter) /T (Bo) /C [0.4 0.8 1]'), highlight('/T (Cy)')]]))
    // (the highlight that nobody wrote anything to has none)
    await marks(v).nth(1).waitFor()
    expect(await marks(v).count()).toBe(2)
    expect(await marks(v).nth(0).getAttribute('aria-label')).toBe('Note by Ann: Which May?')
    const note = marks(v).nth(1)
    // it stands where the file says, in its color
    const [is, want] = [await middle(v, '.de-pdf-note-note'), await at(v, 311, 649)]
    expect(Math.abs(is.x - want.x) + Math.abs(is.y - want.y)).toBeLessThan(3)
    expect(await note.locator('svg').evaluate((el) => getComputedStyle(el).fill)).toBe('rgb(102, 204, 255)')
    await note.click()
    expect(await card(v).locator('.de-pdf-card-text').innerText()).toBe('See the contract\nand the letter')
    expect(await card(v).locator('strong').innerText()).toBe('Bo')
    // the other one in its place, then a press elsewhere
    await marks(v).nth(0).click()
    expect(await card(v).count()).toBe(1)
    expect(await card(v).innerText()).toContain('Which May?')
    expect(await card(v).locator('time').getAttribute('datetime')).toBe('2026-05-04T10:15:00.000Z')
    await v.page.mouse.click(500, 700)
    await card(v).waitFor({ state: 'detached' })
    // a double click leaves it open, a click later closes it
    await note.dblclick()
    expect(await card(v).count()).toBe(1)
    await v.page.waitForTimeout(600)
    await note.click()
    await card(v).waitFor({ state: 'detached' })
    expect(v.errors).toEqual([])
  })

  test('a click on the marked text opens its note; the text is still selected with the mouse', async () => {
    const v = await open(notedPdf([[highlight('/Contents (Which May?)')]]))
    await marks(v).first().waitFor()
    const p = await at(v, 150, 707)
    await v.page.mouse.click(p.x, p.y)
    expect(await card(v).innerText()).toContain('Which May?')
    await v.page.keyboard.press('Escape')
    await card(v).waitFor({ state: 'detached' })
    const [from, to] = [await at(v, 101, 707), await at(v, 215, 707)]
    await v.page.mouse.move(from.x, from.y)
    await v.page.mouse.down()
    await v.page.mouse.move(to.x, to.y, { steps: 8 })
    await v.page.mouse.up()
    expect(await v.page.evaluate(() => getSelection()!.toString())).toMatch(/^The price/)
    expect(await card(v).count()).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('by keyboard: Tab to a mark, Enter, Escape back to it, Tab on to the next', async () => {
    const v = await open(notedPdf([[highlight('/Contents (First)'), sticky('/Contents (Second)')]]))
    await marks(v).nth(1).waitFor()
    await v.page.locator('.de-pdf').focus()
    const on = () => v.page.evaluate(() => document.activeElement?.getAttribute('aria-label'))
    await v.page.keyboard.press('Tab')
    expect(await on()).toBe('Note: First')
    await v.page.keyboard.press('Enter')
    await card(v).waitFor()
    expect(await v.page.evaluate(() => document.activeElement?.getAttribute('role'))).toBe('dialog')
    await v.page.keyboard.press('Escape')
    await card(v).waitFor({ state: 'detached' })
    expect(await on()).toBe('Note: First')
    await v.page.keyboard.press('Enter')
    await card(v).waitFor()
    // (its button, then on from the mark)
    await v.page.keyboard.press('Tab')
    expect(await on()).toBe('Close note')
    await v.page.keyboard.press('Tab')
    expect(await on()).toBe('Note: Second')
    expect(await card(v).count()).toBe(0)
  })

  test('replies are in the card of what they answer; a state, a part of a group, a text box and a hidden note have no mark', async () => {
    const v = await open(
      notedPdf([[
        sticky('/Contents (Is this right?) /T (Ann) /M (D:20260504100000Z)'), // 10
        '<< /Type /Annot /Subtype /Text /Rect [300 640 320 660] /IRT 12 0 R /Contents (Thanks) /T (Ann) /M (D:20260504120000Z) >>', // a reply to the reply
        '<< /Type /Annot /Subtype /Text /Rect [300 640 320 660] /IRT 10 0 R /F 30 /Contents (Yes) /T (Bo) /M (D:20260504110000Z) >>', // 12
        '<< /Type /Annot /Subtype /Text /Rect [300 640 320 660] /IRT 10 0 R /StateModel (Review) /State (Accepted) /Contents (Accepted set by Cy) /T (Cy) >>',
        '<< /Type /Annot /Subtype /Caret /Rect [220 590 230 610] /Contents (two years) /T (Dee) >>', // 14
        '<< /Type /Annot /Subtype /StrikeOut /Rect [100 595 220 620] /QuadPoints [100 620 220 620 100 595 220 595] /IRT 14 0 R /RT /Group >>',
        '<< /Type /Annot /Subtype /FreeText /Rect [100 400 300 440] /DA (/Helv 12 Tf 0 g) /Contents (on the page itself) >>',
        '<< /Type /Annot /Subtype /Text /Rect [400 640 420 660] /F 2 /Contents (hidden) >>',
      ]]),
    )
    await marks(v).nth(1).waitFor()
    expect(await marks(v).count()).toBe(2)
    await marks(v).nth(0).click()
    expect(await card(v).locator('.de-pdf-card-text').allInnerTexts()).toEqual(['Is this right?', 'Yes', 'Thanks'])
    // (the text struck out is of the note at its end)
    const p = await at(v, 150, 607)
    await v.page.mouse.click(p.x, p.y)
    await v.page.waitForFunction(() => document.querySelector('.de-pdf-card-text')?.textContent === 'two years')
    expect(v.errors).toEqual([])
  })

  test('the card is in view: at the edges, on a phone, with a long text, through a zoom; on a turned page the mark is in its place', async () => {
    const long = Array.from({ length: 80 }, (_, i) => `line ${i + 1}`).join('\\n')
    const v = await open(notedPdf([['<< /Type /Annot /Subtype /Text /Rect [590 5 612 27] /Contents (at the edge) >>', sticky(`/Contents (${long})`)]]), {}, { width: 320, height: 480 })
    await marks(v).first().waitFor()
    const inView = async () => {
      const [b, s] = [(await card(v).boundingBox())!, (await v.page.locator('.de-pdf').boundingBox())!]
      expect(b.x).toBeGreaterThanOrEqual(s.x)
      expect(b.x + b.width).toBeLessThanOrEqual(s.x + s.width)
      expect(b.y).toBeGreaterThanOrEqual(s.y)
      expect(b.y + b.height).toBeLessThanOrEqual(s.y + s.height)
    }
    await marks(v).nth(1).click()
    await inView()
    await v.page.keyboard.press('End')
    await v.page.waitForFunction(() => { const c = document.querySelector('.de-pdf-card')!; return c.scrollTop > 100 && c.scrollTop + c.clientHeight >= c.scrollHeight - 2 })
    await v.page.evaluate(() => window.__ctl.setZoom(1.5))
    await v.page.waitForTimeout(300)
    await v.page.keyboard.press('Escape')
    await v.page.evaluate(() => window.__ctl.setZoom('fit'))
    // (the zoom control lies over that corner here)
    await marks(v).first().focus()
    await v.page.keyboard.press('Enter')
    await card(v).waitFor()
    await inView()
    const [m, p] = [(await marks(v).first().boundingBox())!, (await v.page.locator('.de-pdf-page').boundingBox())!]
    expect(m.x + m.width).toBeLessThanOrEqual(p.x + p.width + 0.5)
    expect(m.y + m.height).toBeLessThanOrEqual(p.y + p.height + 0.5)

    // turned a quarter to the right: what was at the left is at the top
    const w = await open(notedPdf([[highlight('/Contents (x)'), sticky('/Contents (y)')]], 90))
    await marks(w).nth(1).waitFor()
    const [n, b] = [await middle(w, '.de-pdf-note-note'), (await w.page.locator('.de-pdf-page').boundingBox())!]
    expect(Math.abs((n.x - b.x) / b.width - 649 / 842)).toBeLessThan(0.01)
    expect(Math.abs((n.y - b.y) / b.height - 311 / 595)).toBeLessThan(0.01)
    expect(v.errors).toEqual([])
  })

  /** the mark and the card in the view, once the layout is done: whether both are in it, the card is beside the mark, and has the keyboard */
  const beside = (v: Viewer) =>
    v.page.evaluate(() => {
      const c = document.querySelector('.de-pdf-card')
      const m = document.querySelector('.de-pdf-note[aria-expanded="true"]')
      const s = document.querySelector('.de-pdf')!
      if (!c || !m) return `card ${!!c}, mark ${!!m}`
      const [a, b, o] = [c, m, s].map((e) => e.getBoundingClientRect())
      const [w, h] = [s.clientWidth, s.clientHeight]
      const inside = (r: DOMRect) => r.left >= o.left - 1 && r.top >= o.top - 1 && r.right <= o.left + w + 1 && r.bottom <= o.top + h + 1
      const far = Math.max(a.left - b.right, b.left - a.right, a.top - b.bottom, b.top - a.bottom)
      return inside(a) && inside(b) && far < 20 && c.contains(document.activeElement) ? 'beside' : `mark ${Math.round(b.top - o.top)} card ${Math.round(a.top - o.top)}, ${Math.round(far)} apart, view ${w} x ${h}, focus ${document.activeElement?.className}`
    })
  /** the zoom set, and looked at in the same frame */
  const zoomed = async (v: Viewer, ...z: (number | 'fit')[]) => {
    await v.page.evaluate(async (z) => { for (const x of z) window.__ctl.setZoom(x); await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))) }, z)
    return beside(v)
  }

  test('a card that is open stays beside its mark when the zoom, the window or the page sizes change', async () => {
    const at = (x: number, y: number) => `<< /Type /Annot /Subtype /Text /Rect [${x} ${y} ${x + 20} ${y + 20}] /Contents (It stays) >>`
    for (const [x, y] of [[300, 640], [565, 40], [10, 800], [560, 420]]) {
      const v = await open(notedPdf([[], [], [at(x, y)], [], []]), {}, { width: 1000, height: 700 })
      const out: Record<string, string> = {}
      const note = marks(v, 3).first()
      for (const from of [2, 1, 'fit', 0.5] as const) {
        await v.page.evaluate((z) => { window.__ctl.setZoom(z); window.__ctl.gotoPage(3) }, from)
        await note.waitFor()
        await note.evaluate((el) => el.scrollIntoView({ block: 'center', inline: 'center' }))
        await note.focus()
        await v.page.keyboard.press('Enter')
        await card(v).waitFor()
        for (const to of [[0.5], [1], ['fit'], [2], [3], [0.75], [2, 0.5], [0.5, 2]] as (number | 'fit')[][]) {
          out[`${from} to ${to}`] = await zoomed(v, ...to)
          await v.page.waitForTimeout(50)
          out[`${from} to ${to}, later`] = await beside(v)
        }
        await v.page.setViewportSize({ width: 420, height: 500 })
        await v.page.waitForTimeout(200)
        out[`${from}, narrower`] = await beside(v)
        await v.page.setViewportSize({ width: 1000, height: 700 })
        await v.page.waitForTimeout(200)
        out[`${from}, wider`] = await beside(v)
        await v.page.keyboard.press('Escape')
        expect(await note.evaluate((el) => el === document.activeElement)).toBe(true)
      }
      expect([x, y, Object.entries(out).filter(([, r]) => r !== 'beside')]).toEqual([x, y, []])
      expect(v.errors).toEqual([])
    }
  }, 120_000)

  test('pages of different widths: a card that is open stays beside its mark through a zoom, also sideways', async () => {
    const widths = [595, 1400, 300, 595]
    const v = await open(notedPdf(widths.map((w) => [`<< /Type /Annot /Subtype /Text /Rect [${w - 60} 340 ${w - 40} 360] /Contents (of ${w}) >>`]), 0, widths), {}, { width: 700, height: 600 })
    const out: [string, string][] = []
    for (const [i, w] of widths.entries()) {
      await v.page.evaluate((n) => { window.__ctl.setZoom('fit'); window.__ctl.gotoPage(n) }, i + 1)
      await marks(v, i + 1).waitFor()
      await marks(v, i + 1).evaluate((el) => el.scrollIntoView({ block: 'center' }))
      await marks(v, i + 1).focus()
      await v.page.keyboard.press('Enter')
      await card(v).waitFor()
      for (const z of [1, 2, 0.5, 3, 'fit'] as const) out.push([`${w}: ${z}`, await zoomed(v, z)])
      await v.page.keyboard.press('Escape')
    }
    expect(out.filter(([, r]) => r !== 'beside')).toEqual([])
  })

  test('scrolled away it stays with its mark; far away it closes, and the keyboard is in the pages', async () => {
    const v = await open(notedPdf([[sticky('/Contents (Which May?)')], [], [], [], []]), {}, { width: 1000, height: 700 })
    await marks(v).first().click()
    await card(v).waitFor()
    const by = (y: number) => v.page.evaluate(async (y) => { document.querySelector('.de-pdf')!.scrollTop = y; await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))) }, y)
    await by(620)
    expect(await beside(v)).toContain('mark -')
    // (a zoom does not take the view back to it)
    await zoomed(v, 0.9)
    expect(await v.page.evaluate(() => document.querySelector('.de-pdf')!.scrollTop)).toBeGreaterThan(400)
    await by(100)
    expect(await beside(v)).toBe('beside')
    await v.page.evaluate(() => window.__ctl.gotoPage(5))
    await card(v).waitFor({ state: 'detached' })
    expect(await v.page.evaluate(() => document.activeElement!.classList.contains('de-pdf'))).toBe(true)
    expect(v.errors).toEqual([])
  })

  /** the view and the open note, in the pixels of the pages: how much of the mark is in view (0 none, 1 a part, 2 all), and of the card */
  const look = (v: Viewer) =>
    v.page.evaluate(async () => {
      await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)))
      const s = document.querySelector<HTMLElement>('.de-pdf')!
      const o = s.getBoundingClientRect()
      const box = (e: Element | null) => {
        if (!e) return null
        const r = e.getBoundingClientRect()
        return { x: r.left - o.left + s.scrollLeft, y: r.top - o.top + s.scrollTop, w: r.width, h: r.height }
      }
      const c = document.querySelector('.de-pdf-card')
      return { x: s.scrollLeft, y: s.scrollTop, w: s.clientWidth, h: s.clientHeight, mark: box(document.querySelector('.de-pdf-note-beside'))!, card: box(c), keys: !!c?.contains(document.activeElement) }
    })
  type Look = Awaited<ReturnType<typeof look>>
  const seen = (l: Look, r: { x: number; y: number; w: number; h: number } | null, x = l.x, y = l.y) =>
    !r ? -1 : r.x >= x - 1 && r.y >= y - 1 && r.x + r.w <= x + l.w + 1 && r.y + r.h <= y + l.h + 1 ? 2 : r.x < x + l.w && r.x + r.w > x && r.y < y + l.h && r.y + r.h > y ? 1 : 0
  const scrollTo = (v: Viewer, x: number, y: number) => v.page.evaluate(([x, y]) => document.querySelector('.de-pdf')!.scrollTo(x, y), [x, y])
  const lines = (n: number) => Array.from({ length: n }, (_, i) => `line ${i + 1}`).join('\\n')

  test('opened by a click on its text while its mark is out of view, the card is in the view', async () => {
    // a phone, scrolled to the right of … the left part of a highlighted line
    const wide = highlight('/Contents (Which May?)').replace('[100 695 220 720]', '[100 695 480 720]').replace('100 720 220 720 100 695 220 695', '100 720 480 720 100 695 480 695')
    const v = await open(notedPdf([[wide]]), {}, { width: 390, height: 600 })
    await marks(v).waitFor()
    await zoomed(v, 2)
    await scrollTo(v, 200, 0)
    let l = await look(v)
    expect(seen(l, l.mark)).toBe(0)
    const p = await at(v, 150, 707)
    await v.page.mouse.click(p.x, p.y)
    await card(v).waitFor()
    l = await look(v)
    expect([seen(l, l.card), l.keys, l.x, l.y]).toEqual([2, true, 200, 0])

    // the second of two lines, the first above the view
    const two = highlight('/Contents (Which May?)').replace('[100 695 220 720]', '[100 595 220 720]').replace('100 695 220 695]', '100 695 220 695 100 620 220 620 100 595 220 595]')
    const w = await open(notedPdf([[two]]), {}, { width: 800, height: 500 })
    await marks(w).waitFor()
    await zoomed(w, 2)
    l = await look(w)
    await scrollTo(w, 0, l.mark.y + 60)
    l = await look(w)
    expect(seen(l, l.mark)).toBe(0)
    const q = await at(w, 150, 607)
    await w.page.mouse.click(q.x, q.y)
    await card(w).waitFor()
    const m = await look(w)
    expect([seen(m, m.card), m.keys, m.x, m.y]).toEqual([2, true, l.x, l.y])
  })

  test('a long note scrolled until its mark is out of view: a lower or a narrower window does not move the view, nor the card', async () => {
    const v = await open(notedPdf([[highlight(`/Contents (${lines(80)})`)], []]), {}, { width: 800, height: 600 })
    await marks(v).waitFor()
    await zoomed(v, 2)
    await marks(v).click()
    await card(v).waitFor()
    let l = await look(v)
    await scrollTo(v, l.x, l.mark.y + 99)
    l = await look(v)
    expect([seen(l, l.mark), seen(l, l.card)]).toEqual([0, 1])
    for (const [width, height] of [[800, 540], [760, 540], [760, 600], [800, 600]]) {
      await v.page.setViewportSize({ width, height })
      await v.page.waitForTimeout(150)
      const m = await look(v)
      expect([m.y, Math.round(m.card!.y - m.mark.y), Math.round(m.card!.x - m.mark.x)]).toEqual([l.y, Math.round(l.card!.y - l.mark.y), Math.round(l.card!.x - l.mark.x)])
    }
    // (a zoom has it at the mark again, which stays out of view)
    await zoomed(v, 1.7)
    l = await look(v)
    expect([seen(l, l.mark), Math.round(l.card!.y - l.mark.y - l.mark.h)]).toEqual([0, 6])
    await scrollTo(v, l.x, l.mark.y - 100)
    expect(await beside(v)).toBe('beside')
  })

  test('every way to open a note, wherever its mark is: the card is in the view, which only a mark that would leave it moves', async () => {
    // a large part of the page is highlighted; its mark is at the upper right corner, or at the lower left one where the others have links
    const link = (x: number, y: number) => `<< /Type /Annot /Subtype /Link /Rect [${x - 4} ${y - 4} ${x + 4} ${y + 4}] /Border [0 0 0] /A << /S /URI /URI (https://example.net/) >> >>`
    const file = (low: boolean, text: string) =>
      notedPdf([[`<< /Type /Annot /Subtype /Highlight /Rect [120 200 480 680] /QuadPoints [120 680 480 680 120 200 480 200] /C [1 1 0] /Contents (${text}) >>`, '<< /Type /Annot /Subtype /Text /Rect [40 740 60 760] /Contents (another) >>', ...(low ? [link(480, 680), link(120, 680), link(480, 200)] : [])], []])
    /** where the middle of the mark is put, from the upper left corner of the view */
    const places: Record<string, [low: boolean, at: (w: number, h: number) => [number, number]]> = {
      'in view': [false, (w, h) => [w / 2, h / 2]],
      above: [false, (w) => [w / 2, -70]],
      below: [true, (w, h) => [w / 2, h + 50]],
      left: [true, (_, h) => [-70, h / 2]],
      right: [false, (w, h) => [w + 50, h / 2]],
      'cut above': [false, (w) => [w / 2, 0]],
      'cut below': [true, (w, h) => [w / 2, h]],
      'cut at the left': [true, (_, h) => [0, h / 2]],
      'cut at the right': [false, (w, h) => [w, h / 2]],
    }
    const size = { width: 390, height: 500 }
    const text = async (v: Viewer) => {
      const p = await v.page.evaluate(() => {
        const s = document.querySelector('.de-pdf')!.getBoundingClientRect()
        const page = document.querySelector('.de-pdf-page')!.getBoundingClientRect()
        const [k, l] = [page.width / 595, page.height / 842]
        for (let y = s.top + 12; y < s.bottom - 60; y += 12)
          for (let x = s.left + 12; x < s.right - 20; x += 12) {
            const [px, py] = [(x - page.left) / k, 842 - (y - page.top) / l]
            if (px > 125 && px < 475 && py > 205 && py < 675 && document.elementFromPoint(x, y)?.closest('.de-pdf-page') && !document.elementFromPoint(x, y)!.closest('button, a')) return { x, y }
          }
        return null
      })
      if (!p) throw new Error('no marked text in view')
      await v.page.mouse.click(p.x, p.y)
    }
    const enter = async (v: Viewer, sel: string) => {
      await v.page.locator(sel).evaluate((el) => (el as HTMLElement).focus({ preventScroll: true }))
      await v.page.keyboard.press('Enter')
    }
    const ways: Record<string, (v: Viewer, shown: boolean) => Promise<void>> = {
      'a click on the mark': async (v, shown) => {
        // (what is not in view is not clicked: by its text again)
        if (!shown) return text(v)
        const p = await v.page.locator('.de-pdf-note-beside').evaluate((el) => {
          const [r, s] = [el, document.querySelector('.de-pdf')!].map((e) => e.getBoundingClientRect())
          return { x: (Math.max(r.left, s.left) + Math.min(r.right, s.right)) / 2, y: (Math.max(r.top, s.top) + Math.min(r.bottom, s.bottom)) / 2 }
        })
        await v.page.mouse.click(p.x, p.y)
      },
      'a click on the text': text,
      'Enter on the mark': (v) => enter(v, '.de-pdf-note-beside'),
      'a second note': async (v) => {
        await enter(v, '.de-pdf-note-note')
        await card(v).waitFor()
        await text(v)
        await v.page.waitForFunction(() => !document.querySelector('.de-pdf-card')?.textContent?.includes('another'))
      },
      'the same again': async (v) => {
        await text(v)
        await card(v).waitFor()
        await v.page.keyboard.press('Escape')
        await card(v).waitFor({ state: 'detached' })
        await text(v)
      },
    }
    const resized = async (v: Viewer, width: number, height: number) => {
      await v.page.setViewportSize({ width, height })
      await v.page.waitForFunction((w) => innerWidth === w, width)
      await v.page.waitForTimeout(60)
    }
    const thens: Record<string, (v: Viewer) => Promise<unknown>> = {
      'a lower window': (v) => resized(v, 390, 440),
      'a narrower window': (v) => resized(v, 350, 500),
      'a wider window': (v) => resized(v, 700, 560),
      'a larger zoom': (v) => zoomed(v, 2.6),
      'a smaller zoom': (v) => zoomed(v, 0.8),
    }
    const wrong: string[] = []
    let n = 0
    for (const low of [false, true]) {
      for (const long of [false, true]) {
        const v = await open(file(low, long ? lines(80) : 'Which May?'), {}, size)
        await marks(v).first().waitFor()
        for (const [place, [is, at]] of Object.entries(places)) {
          if (is !== low) continue
          const put = async () => {
            await resized(v, size.width, size.height)
            await zoomed(v, 2)
            const l = await look(v)
            const [x, y] = at(l.w, l.h)
            await scrollTo(v, Math.round(l.mark.x + 9 - x), Math.round(l.mark.y + 9 - y))
            return look(v)
          }
          /** where the view goes with no note open */
          const alone: Record<string, Look> = {}
          for (const [then, go] of Object.entries(thens)) {
            await put()
            await go(v)
            alone[then] = await look(v)
          }
          for (const [i, [way, openIt]] of Object.entries(ways).entries())
            for (const [j, [then, go]] of Object.entries(thens).entries()) {
              // (all with a short text or a long one, every other time)
              if (!process.env.NOTES_ALL && (i + j) % 2 !== Number(long)) continue
              const say = (what: string, ...ls: Look[]) => wrong.push(`${place}, ${way}, ${then}${long ? ', long' : ''}: ${what} ${ls.map((l) => JSON.stringify(l)).join(' ')}`)
              n++
              const from = await put()
              const was = seen(from, from.mark)
              if (was !== (place === 'in view' ? 2 : place.startsWith('cut') ? 1 : 0)) say('the mark is not there', from)
              await openIt(v, was > 0)
              await card(v).waitFor()
              const opened = await look(v)
              if (seen(opened, opened.card) !== 2 || !opened.keys) say('opened outside the view', opened)
              if (opened.x !== from.x || opened.y !== from.y) say('opening moved the view', from, opened)
              await go(v)
              const l = await look(v)
              const now = seen(l, l.mark)
              if (seen(l, l.mark, alone[then].x, alone[then].y) >= was) {
                if (Math.abs(l.x - alone[then].x) > 1 || Math.abs(l.y - alone[then].y) > 1) say('the view moved', alone[then], l)
              } else if (now !== 2) say('the mark left the view', l)
              if (seen(l, l.card) !== 2) say('the card left the view', l)
              if (!l.keys) say('the keyboard left the card', l)
              // back to the mark: the view is where it was put, and the next zoom has the card at it
              await scrollTo(v, Math.max(0, l.mark.x - l.w / 2), Math.max(0, l.mark.y - l.h / 2))
              const back = await look(v)
              if (seen(back, back.mark) !== 2) say('not scrolled back', back)
              const b = await zoomed(v, 1.4)
              if (b !== 'beside') say(`after a zoom there: ${b}`)
              await v.page.keyboard.press('Escape')
              await card(v).waitFor({ state: 'detached' })
            }
        }
        expect(v.errors).toEqual([])
      }
    }
    expect(wrong).toEqual([])
    expect(n).toBeGreaterThanOrEqual(225)
  }, 240_000)

  test('a note far outside its page: its mark at the edge of the page, and the card at the mark', async () => {
    const far = (rect: string, more = '') => `<< /Type /Annot /Subtype /Text /Rect [${rect}] /Contents (far) ${more} >>`
    const v = await open(notedPdf([[far('100 -5000 120 -4980'), far('9000 600 9020 620'), far('-900 5000 -880 5020'), far('100 -900 120 -880', '/AP << /N 4 0 R >>'), highlight('/Contents (x)').replace('/Rect [100 695 220 720]', '/Rect [100 -3000 220 -2975]')], []]), {}, { width: 700, height: 600 })
    await marks(v).nth(4).waitFor()
    for (let i = 0; i < 5; i++) {
      await marks(v).nth(i).evaluate((el) => el.scrollIntoView({ block: 'center' }))
      await marks(v).nth(i).focus()
      await v.page.keyboard.press('Enter')
      await card(v).waitFor()
      expect([i, await beside(v)]).toEqual([i, 'beside'])
      await v.page.keyboard.press('Escape')
    }
  })

  test('the card has a button that closes it, large enough for a finger; what the viewer says is marked with its language', async () => {
    const long = Array.from({ length: 80 }, (_, i) => `line ${i + 1}`).join('\\n')
    for (const touch of [false, true]) {
      const v = await viewer({ src: 'gen/notes.pdf', name: 'notes.pdf', controller: 1 }, { viewport: { width: 390, height: 600 }, touch, setup: (v) => v.ctx.route('**/gen/*', (r) => r.fulfill({ body: Buffer.from(notedPdf([[sticky(`/Contents (${long}) /T (Ann)`), sticky('').replace('300 640 320 660', '100 440 120 460')]])) })) })
      await v.page.evaluate(() => window.__setProps({ strings: { lang: 'de', pdf: { noteClose: 'Notiz schließen', noteEmpty: 'Kein Text' } } } as never))
      await marks(v).first().click()
      const button = card(v).getByRole('button', { name: 'Notiz schließen' })
      const b = (await button.boundingBox())!
      expect([touch, b.width >= (touch ? 44 : 24), b.height >= (touch ? 44 : 24)]).toEqual([touch, true, true])
      expect(await marks(v).first().getAttribute('lang')).toBe('de')
      expect(await card(v).evaluate((el) => [el, ...el.querySelectorAll('strong, .de-pdf-card-text')].map((x) => (x as HTMLElement).lang))).toEqual(['de', '', ''])
      // (there as the text is scrolled, which does not go under it)
      await card(v).evaluate((el) => (el.scrollTop = 500))
      const [c, x, text] = await Promise.all([card(v), button, card(v).locator('.de-pdf-card-text')].map(async (l) => (await l.boundingBox())!))
      expect(x.y - c.y).toBeLessThan(10)
      expect(text.x + text.width).toBeLessThanOrEqual(x.x)
      await button.click()
      await card(v).waitFor({ state: 'detached' })
      expect(await marks(v).first().evaluate((el) => el === document.activeElement)).toBe(true)
      await marks(v).nth(1).click()
      expect(await card(v).evaluate((el) => [...el.querySelectorAll('.de-pdf-card-text')].map((x) => [x.textContent, x.getAttribute('lang')]))).toEqual([['Kein Text', null]])
      expect(v.errors).toEqual([])
    }
  })

  test('a card with thousands of replies is not drawn again as the pages are scrolled', async () => {
    const v = await open(notedPdf([Array.from({ length: 4000 }, (_, i) => sticky(`/Contents (n${i}) /T (Ann) /M (D:20260504101500Z) ${i ? '/IRT 10 0 R' : ''}`)), [], []]))
    await marks(v).first().click()
    await card(v).waitFor()
    const dates = await v.page.evaluate(async () => {
      let n = 0
      const own = Date.prototype.toLocaleString
      Date.prototype.toLocaleString = function (...a) { n++; return own.apply(this, a as []) }
      const el = document.querySelector('.de-pdf')!
      for (let i = 0; i < 10; i++) { el.scrollTop += 20; await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))) }
      Date.prototype.toLocaleString = own
      return n
    })
    expect(dates).toBe(0)
  })

  test('two viewers of one file on a page: a click on a mark of one closes the card of the other', async () => {
    const v = await open(notedPdf([[sticky('/Contents (Which May?)')]]), {}, { width: 1200, height: 700 })
    await marks(v).first().click()
    await card(v).waitFor()
    // (a mark of another viewer: the same name, elsewhere in the page)
    await v.page.evaluate(() => { const b = document.querySelector<HTMLElement>('.de-pdf-note')!.cloneNode(true) as HTMLElement; b.id = 'other'; b.style.cssText = 'position:fixed;left:0;top:60px;z-index:99;width:30px;height:30px'; document.body.append(b) })
    await v.page.mouse.click(15, 75)
    await card(v).waitFor({ state: 'detached' })
  })

  test('in a file with pages of different widths the mark and the card are where the note is, at Fit and at a zoom', async () => {
    const widths = [595, 1400, 300]
    const v = await open(notedPdf(widths.map((w) => [`<< /Type /Annot /Subtype /Text /Rect [${w / 2 - 10} 640 ${w / 2 + 10} 660] /Contents (of ${w}) >>`]), 0, widths), {}, { width: 700, height: 800 })
    for (const zoom of ['fit', 0.5, 1.5] as const) {
      await v.page.evaluate((z) => window.__ctl.setZoom(z), zoom)
      for (const [i, w] of widths.entries()) {
        await v.page.evaluate((n) => window.__ctl.gotoPage(n), i + 1)
        await marks(v, i + 1).waitFor()
        await marks(v, i + 1).evaluate((el) => el.scrollIntoView({ block: 'center', inline: 'center' }))
        await v.page.waitForTimeout(200)
        await marks(v, i + 1).focus()
        await v.page.keyboard.press('Enter')
        await card(v).waitFor()
        expect(await card(v).innerText()).toContain(`of ${w}`)
        const [c, m, p] = await Promise.all([card(v), marks(v, i + 1), v.page.locator(`.de-pdf-page[data-page="${i + 1}"]`)].map(async (x) => (await x.boundingBox())!))
        // the mark at the middle of its page
        expect(Math.abs((m.x + m.width / 2 - p.x) / p.width - 0.5)).toBeLessThan(0.02)
        // the card right under (or over) the place of the note, which is larger than its mark at 150 %, and over it from side to side
        expect(Math.min(Math.abs(c.y - m.y - m.height), Math.abs(m.y - c.y - c.height))).toBeLessThan(20)
        expect(c.x).toBeLessThanOrEqual(m.x + m.width)
        expect(c.x + c.width).toBeGreaterThanOrEqual(m.x)
        await v.page.keyboard.press('Escape')
      }
    }
    expect(v.errors).toEqual([])
  })

  test('comments={false} hides them, and a note is on its own page', async () => {
    const body = notedPdf([[], [sticky('/Contents (page two)')]])
    const v = await open(body)
    await v.page.evaluate(() => window.__ctl.gotoPage(2))
    await marks(v, 2).waitFor()
    expect(await marks(v, 1).count()).toBe(0)
    await marks(v, 2).click()
    const [b, m] = [(await card(v).boundingBox())!, (await marks(v, 2).boundingBox())!]
    expect(Math.abs(b.y - (m.y + m.height))).toBeLessThan(12)
    const w = await open(body, { comments: false })
    await w.page.evaluate(() => window.__ctl.gotoPage(2))
    await w.page.locator('.de-pdf-page[data-page="2"] canvas').waitFor()
    await w.page.waitForTimeout(300)
    expect(await marks(w, 2).count()).toBe(0)
  })

  test('the keyboard stays in the pages when the page of the mark, or the card, goes', async () => {
    const v = await open(notedPdf([[highlight('/Contents (Which May?)')], [], []]))
    await marks(v).first().waitFor()
    const p = await at(v, 150, 707)
    await v.page.mouse.click(p.x, p.y)
    await card(v).waitFor()
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('End')
    await marks(v).first().waitFor({ state: 'detached' })
    await v.page.keyboard.press('Home')
    await marks(v).first().waitFor()
    expect(await v.page.evaluate(() => document.querySelector('.de-pdf')!.scrollTop)).toBe(0)
    // hidden by the host while one is open: it does not come back with the marks
    await marks(v).first().click()
    await card(v).waitFor()
    await v.page.evaluate(() => window.__setProps({ comments: false }))
    await card(v).waitFor({ state: 'detached' })
    expect(await v.page.evaluate(() => document.activeElement!.classList.contains('de-pdf'))).toBe(true)
    await v.page.evaluate(() => window.__setProps({ comments: undefined }))
    await marks(v).first().waitFor()
    expect(await card(v).count()).toBe(0)
  })

  test('a mark does not lie over a link beside the highlight', async () => {
    const link = '<< /Type /Annot /Subtype /Link /Rect [217 716 225 726] /Border [0 0 0] /A << /S /URI /URI (https://example.net/) >> >>'
    const v = await open(notedPdf([[link, highlight('/Contents (note)')]]))
    await marks(v).first().waitFor()
    const p = await at(v, 221, 721)
    expect(await v.page.evaluate(({ x, y }) => document.elementFromPoint(x, y)!.closest('a')?.getAttribute('href'), p)).toBe('https://example.net/')
    await marks(v).first().click()
    expect(await card(v).innerText()).toContain('note')
  })

  test('thousands of replies, each to the one before it, are one thread, and the page is shown at once', async () => {
    const v = await open(notedPdf([Array.from({ length: 16000 }, (_, i) => sticky(`/Contents (n${i}) ${i ? `/IRT ${9 + i} 0 R` : ''}`))]))
    const t = performance.now()
    await marks(v).first().waitFor()
    // (20 s where each reply was followed up to the first note)
    expect(performance.now() - t).toBeLessThan(10_000)
    expect(await marks(v).count()).toBe(1)
  })
})

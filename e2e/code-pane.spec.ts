/**
 * The Code pane and the document built again from it: the same document to the person. Every build is held and let
 * through by the test (its message to the worker), so nothing here goes by how fast the machine is.
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { gunzipSync } from 'node:zlib'
import { docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

/** holds back the worker messages of the methods named in `window.__hold` until `window.__release()` */
function gate() {
  const w = window as unknown as { __hold: string[]; __held: [Worker, unknown[]][]; __release: () => void }
  const post = Worker.prototype.postMessage
  w.__hold = []
  w.__held = []
  Worker.prototype.postMessage = function (this: Worker, ...args: unknown[]) {
    const msg = args[0] as { method?: string }
    if (w.__hold.includes(msg?.method ?? '')) w.__held.push([this, args])
    else post.apply(this, args as [unknown])
  }
  w.__release = () => {
    w.__hold = []
    for (const [worker, args] of w.__held.splice(0)) post.apply(worker, args as [unknown])
  }
}
const hold = (v: Viewer, ...methods: string[]) => v.page.evaluate((m) => void ((window as any).__hold = m), methods)
/** waits until `n` messages are held, then lets them through */
async function release(v: Viewer, n = 1) {
  await v.page.waitForFunction((k) => (window as any).__held.length >= k, n)
  await v.page.evaluate(() => (window as any).__release())
}

async function open(text: string, name: string, extra: Record<string, unknown> = {}) {
  const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true }, { setup: (x) => x.page.addInitScript(gate) })
  await openText(v, text, name, extra)
  return v
}
async function openText(v: Viewer, text: string, name: string, extra: Record<string, unknown> = {}) {
  await v.page.evaluate(([t, n, x]) => window.__setProps({ src: new Blob([t as string]), name: n as string, ...(x as object) }), [text, name, extra] as const)
  await v.page.waitForFunction((n) => window.__events.filter((e) => e.type === 'load').length > 1 && document.querySelector('.de-bar .de-title')?.textContent === n, name)
  await v.page.locator('.de-page-inner, [data-testid=de-picture] img').first().waitFor()
}

const input = (v: Viewer) => v.page.getByTestId('de-source-input')
const pane = async (v: Viewer) => {
  await v.page.getByTestId('de-code-toggle').click()
  await input(v).waitFor()
}
const focused = (v: Viewer) => v.page.evaluate(() => document.activeElement?.getAttribute('data-testid') || document.activeElement?.className || document.activeElement?.tagName)
/** the caret in the pane after `after` */
const caretAfter = (v: Viewer, after: string) =>
  input(v).evaluate((el: HTMLTextAreaElement, a) => {
    el.focus()
    const at = el.value.indexOf(a) + a.length
    el.setSelectionRange(at, at)
  }, after)
/** waits until the view built from the source now in the pane has taken the place of the one shown */
async function built(v: Viewer, trigger: () => Promise<unknown>) {
  await v.page.evaluate(() => void ((window as any).__was = document.querySelector('.de-main .de-scroll')))
  await hold(v, 'open')
  await trigger()
  await release(v)
  await v.page.waitForFunction(() => {
    const now = document.querySelector('.de-main .de-scroll')
    return !!now && now !== (window as any).__was && !!now.querySelector('.de-page-inner, img')
  })
}

describe('the Code pane keeps the keyboard while the page is built again (#698)', () => {
  for (const [name, text, after] of [
    ['a.md', '# Notes\n\nFirst paragraph.\n\nSecond paragraph.\n', 'First paragraph.'],
    ['a.html', '<h1>Notes</h1>\n<p>First paragraph.</p>\n<p>Second paragraph.</p>\n', 'First paragraph.'],
    ['a.mmd', 'flowchart LR\n  A[First] --> B\n', '--> B'],
  ]) {
    test(name!, async () => {
      const v = await open(text!, name!)
      await pane(v)
      await caretAfter(v, after!)
      const word = name === 'a.mmd' ? ' & C' : ' one'
      const rest = name === 'a.mmd' ? ' & D' : ' two'
      await built(v, () => v.page.keyboard.type(word))
      expect(await focused(v)).toBe('de-source-input')
      await built(v, () => v.page.keyboard.type(rest))
      expect(await focused(v)).toBe('de-source-input')
      expect(await input(v).inputValue()).toBe(text!.replace(after!, after! + word + rest))
      // the pane's own undo history is the one it had: the field was never made anew
      for (let i = 0; i < 20 && (await input(v).inputValue()) !== text; i++) await v.page.keyboard.press('ControlOrMeta+z')
      expect(await input(v).inputValue()).toBe(text!)
    })
  }

  test('typed while a build is held, and typed on: all of it, in order; the focus elsewhere in the viewer stays', async () => {
    const v = await open('one\n', 'a.md')
    await pane(v)
    await caretAfter(v, 'one')
    await hold(v, 'open')
    await v.page.keyboard.type(' two')
    await v.page.waitForFunction(() => (window as any).__held.length === 1)
    await v.page.keyboard.type(' three')
    // the first build is overtaken: its worker is ended, and the second is the one shown
    await v.page.waitForFunction(() => (window as any).__held.length === 2)
    await v.page.locator('.de-split-handle').focus()
    await v.page.evaluate(() => (window as any).__release())
    await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('one two three'))
    expect(await focused(v)).toBe('de-split-handle')
    expect(await input(v).inputValue()).toBe('one two three\n')
  })

  test('the keyboard that was in the page goes to the page built again', async () => {
    const v = await open('one\n', 'a.md')
    await pane(v)
    await caretAfter(v, 'one')
    await built(v, async () => {
      await v.page.keyboard.type(' two')
      await v.page.locator('.de-page-inner').click()
    })
    expect(await focused(v)).toBe('de-scroll')
  })

  test('a pane opened after the page was edited takes no keys until it has the text of the page', async () => {
    const v = await open('alpha\n\nomega\n', 'a.md')
    await pane(v)
    await v.page.getByTestId('de-code-toggle').click()
    await v.selectText('alpha', 'end')
    await v.page.keyboard.type(' typed')
    await v.page.waitForFunction(() => window.__events.some((e) => e.type === 'dirty' && e.dirty))
    await hold(v, 'plain.source')
    await v.page.getByTestId('de-code-toggle').click()
    await v.page.waitForFunction(() => (window as any).__held.length === 1)
    // (the older text of the pane is not there to be typed into)
    expect(await input(v).count()).toBe(0)
    await v.page.evaluate(() => (window as any).__release())
    await input(v).waitFor()
    expect(await input(v).inputValue()).toBe('alpha typed\n\nomega\n')
  })

  test('no view takes the focus from a text field of the viewer, in a shadow root too', async () => {
    const v = await open('one\n', 'a.md')
    const got = await v.page.evaluate(async (module) => {
      const { claimFocus } = (await import(/* @vite-ignore */ module)) as typeof import('../src/react/common/hooks')
      const out: unknown[] = []
      for (const shadow of [false, true]) {
        const host = document.body.appendChild(document.createElement('div'))
        const root = shadow ? host.attachShadow({ mode: 'open' }) : host
        const page = document.createElement('div')
        page.innerHTML = '<div class="de-root"><textarea></textarea><input type="checkbox"><button></button><div id="view" tabindex="-1"><textarea></textarea></div></div><input id="outside">'
        root.append(page)
        const view = page.querySelector<HTMLElement>('#view')!
        const active = () => (shadow ? (root as ShadowRoot) : document).activeElement
        for (const sel of ['.de-root > textarea', '#view textarea', 'button', 'input[type=checkbox]', '#outside']) {
          page.querySelector<HTMLElement>(sel)!.focus()
          const took = claimFocus(view)
          out.push([shadow, sel, took, active() === view])
        }
        host.remove()
      }
      return out
    }, `/@fs${import.meta.dir}/../src/react/common/hooks.ts`)
    const rows = (shadow: boolean) => [
      [shadow, '.de-root > textarea', false, false],
      // (a field of the view itself, the grid's keyboard input: the view's to move)
      [shadow, '#view textarea', true, true],
      [shadow, 'button', true, true],
      [shadow, 'input[type=checkbox]', true, true],
      [shadow, '#outside', false, false],
    ]
    expect(got).toEqual([...rows(false), ...rows(true)])
  })
})

/** the block at the top of the page view: what it reads and how far below the view's top it starts */
const atTop = (v: Viewer) =>
  v.page.evaluate(() => {
    const sc = document.querySelector('.de-main .de-scroll')!
    const top = sc.getBoundingClientRect().top
    for (const el of sc.querySelectorAll<HTMLElement>('[data-pa]')) {
      const r = el.getBoundingClientRect()
      if (r.bottom > top + 1) return { text: el.textContent!, dy: Math.round(r.top - top) }
    }
    return null
  })
/** the paragraph at the top, 5 px into it: to the pixel the scroll position rounds to (lines are not whole px high) */
const near = async (v: Viewer, text: string) => {
  const now = (await atTop(v))!
  expect(now.text).toBe(text)
  expect(Math.abs(now.dy + 5)).toBeLessThanOrEqual(1)
}
const status = (v: Viewer) => v.page.waitForFunction(() => /word/.test(document.querySelector('.de-bar')?.textContent ?? ''))
const LONG = Array.from({ length: 6000 }, (_, i) => `Paragraph ${i + 1} of the notes.`).join('\n\n') + '\n'
/** the page at paragraph `n`, a few pixels into it */
async function readAt(v: Viewer, n: number) {
  await status(v)
  await v.page.evaluate(async (at) => {
    const sc = document.querySelector('.de-main .de-scroll')!
    for (let i = 0; i < 60; i++) {
      const el = [...sc.querySelectorAll('[data-pa]')].find((e) => e.textContent === `Paragraph ${at} of the notes.`)
      if (el) return void (sc.scrollTop += el.getBoundingClientRect().top - sc.getBoundingClientRect().top + 5)
      const first = Number(sc.querySelector('[data-pa]')!.textContent!.split(' ')[1])
      sc.scrollTop += (at - first) * 29
      await new Promise((r) => setTimeout(r, 100))
    }
  }, n)
  await v.page.waitForTimeout(200)
  expect(await atTop(v)).toEqual({ text: `Paragraph ${n} of the notes.`, dy: -5 })
}
/** replaces `from` in the pane, as typed */
const retype = async (v: Viewer, from: string, to: string) => {
  await input(v).evaluate((el: HTMLTextAreaElement, f) => {
    el.focus({ preventScroll: true })
    const at = el.value.indexOf(f)
    el.setSelectionRange(at, at + f.length)
  }, from)
  await v.page.keyboard.insertText(to)
}
/** waits until every page of the document shown is laid out */
const settled = async (v: Viewer) => {
  await v.page.waitForFunction(() => !!document.querySelector('.de-main .de-page-inner') && !document.querySelector('.de-main .de-page-skeleton'), null, { timeout: 60_000 })
  await v.page.waitForTimeout(500)
}

describe('the page built again is where it was (#840)', () => {
  test('in a long file: a key, text put in above, text taken out above, at another zoom', async () => {
    const v = await open(LONG, 'long.md')
    await pane(v)
    await readAt(v, 3000)
    await built(v, () => retype(v, 'Paragraph 3001 of', 'Paragraph 3001 of all'))
    await settled(v)
    await near(v, 'Paragraph 3000 of the notes.')
    // the paragraph at the top typed in: it stays at the top
    await built(v, () => retype(v, 'Paragraph 3000 of', 'Paragraph 3000 of all'))
    await settled(v)
    await near(v, 'Paragraph 3000 of all the notes.')
    await built(v, () => retype(v, 'Paragraph 10 of the notes.', 'Paragraph 10 of the notes.\n\nOne.\n\nTwo.\n\nThree.'))
    await settled(v)
    await near(v, 'Paragraph 3000 of all the notes.')
    await built(v, () => retype(v, '\n\nParagraph 2 of the notes.\n\nParagraph 3 of the notes.', ''))
    await settled(v)
    await near(v, 'Paragraph 3000 of all the notes.')
    // zoomed: the zoom stays, and the place
    const fitted = await v.page.locator('.de-zoom').innerText()
    await v.page.locator('.de-zoom button[aria-label^="Zoom in"], .de-zoom button[title^="Zoom in"]').click()
    await v.page.waitForTimeout(300)
    const zoomed = await v.page.locator('.de-zoom').innerText()
    expect(zoomed).not.toBe(fitted)
    const before = (await atTop(v))!
    await built(v, () => retype(v, 'Paragraph 20 of', 'Paragraph 20 of all'))
    await settled(v)
    expect(await v.page.locator('.de-zoom').innerText()).toBe(zoomed)
    expect(await atTop(v)).toEqual(before)
  }, 180_000)

  test('a build overtaken before the page reached its place hands the place on; a reader who scrolls keeps theirs', async () => {
    const v = await open(LONG, 'long.md')
    await pane(v)
    await readAt(v, 3000)
    // a view that has nothing of its file yet (its blocks are held back) is replaced by the next: it hands on the
    // place it was given
    await hold(v, 'open')
    await retype(v, 'Paragraph 4000 of', 'Paragraph 4000 of all')
    await v.page.waitForFunction(() => (window as any).__held.length === 1)
    await v.page.evaluate(() => {
      const w = window as any
      w.__was = document.querySelector('.de-main .de-scroll')
      const held = w.__held.splice(0)
      w.__hold = ['docx.start']
      for (const [worker, args] of held) worker.postMessage(...args)
    })
    await v.page.waitForFunction(() => (window as any).__held.length === 1 && document.querySelector('.de-main .de-scroll') !== (window as any).__was)
    expect(await atTop(v)).toBeNull()
    await hold(v, 'open', 'docx.start')
    await retype(v, 'Paragraph 4001 of', 'Paragraph 4001 of all')
    await v.page.waitForFunction(() => (window as any).__held.length === 2)
    await v.page.evaluate(() => (window as any).__release())
    await settled(v)
    expect(await atTop(v)).toEqual({ text: 'Paragraph 3000 of the notes.', dy: -5 })
    // scrolled by the reader as the new one arrives: it stays where they put it
    await hold(v, 'open')
    await retype(v, 'Paragraph 4002 of', 'Paragraph 4002 of all')
    await v.page.evaluate(() => void ((window as any).__was = document.querySelector('.de-main .de-scroll')))
    await release(v)
    await v.page.waitForFunction(() => {
      const now = document.querySelector('.de-main .de-scroll')
      return !!now && now !== (window as any).__was && now.scrollTop > 0
    })
    await v.page.locator('.de-main .de-scroll').hover()
    await v.page.mouse.wheel(0, -20000)
    await v.page.waitForTimeout(100)
    const theirs = await v.page.locator('.de-main .de-scroll').evaluate((el) => el.scrollTop)
    await settled(v)
    // (not taken back to where the view before was)
    expect((await atTop(v))!.text).not.toBe('Paragraph 3000 of the notes.')
    expect(Math.abs((await v.page.locator('.de-main .de-scroll').evaluate((el) => el.scrollTop)) - theirs)).toBeLessThan(2)
  }, 180_000)

  test('the outline, Find with its match, and the keyboard in its field stay', async () => {
    const md = Array.from({ length: 40 }, (_, i) => `## Part ${i + 1}\n\nThe word needle is here.`).join('\n\n') + '\n'
    const v = await open(md, 'a.md')
    await pane(v)
    await v.page.locator('.de-outline-toggle').click()
    await v.page.locator('.de-page-inner').first().click()
    await v.page.keyboard.press('ControlOrMeta+f')
    await v.page.keyboard.type('needle')
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.press('Enter')
    const count = await v.page.locator('.de-find').innerText()
    await v.page.locator('.de-main .de-scroll').evaluate((el) => (el.scrollTop = 900))
    await v.page.waitForTimeout(300)
    const before = (await atTop(v))!
    // typed in the pane: the keyboard is not taken into the Find bar as it comes back
    await built(v, () => retype(v, '## Part 40', '## Part forty'))
    await settled(v)
    expect(await focused(v)).toBe('de-source-input')
    expect(await v.page.locator('.de-find input').inputValue()).toBe('needle')
    expect(await v.page.locator('.de-find').innerText()).toBe(count)
    expect(await v.page.locator('.de-outline').count()).toBe(1)
    expect(await atTop(v)).toEqual(before)
    // the keyboard in the Find field as the next one comes: it is there still, the caret too
    await built(v, async () => {
      await retype(v, '## Part 39', '## Part last but one')
      await v.page.locator('.de-find input').evaluate((el: HTMLInputElement) => (el.focus(), el.setSelectionRange(3, 3)))
    })
    await settled(v)
    expect(await v.page.evaluate(() => [document.activeElement === document.querySelector('.de-find input'), (document.activeElement as HTMLInputElement).selectionStart])).toEqual([true, 3])
  })
})

describe('Find open over a long file built again', () => {
  test('each text of the document is searched once, not again as every part of it arrives', async () => {
    const n = 3000
    const md = Array.from({ length: n }, (_, i) => `Paragraph ${i + 1} of the notes.`).join('\n\n') + '\n'
    // (a query that matches nothing: one `indexOf` of it for each text searched)
    const count = () => {
      const indexOf = String.prototype.indexOf
      ;(window as any).__searched = 0
      String.prototype.indexOf = function (this: string, q: string, from?: number) {
        if (q === 'zzqx') (window as any).__searched++
        return indexOf.call(this, q, from)
      }
    }
    const v = await viewer({ src: 'samples/sample.docx', editable: true }, { setup: (x) => x.page.addInitScript(gate) })
    await v.page.evaluate(count)
    await openText(v, md, 'a.md')
    await settled(v)
    await pane(v)
    await v.page.locator('.de-page-inner').first().click()
    await v.page.keyboard.press('ControlOrMeta+f')
    await v.page.keyboard.type('zzqx')
    await v.page.waitForFunction((k) => (window as any).__searched >= k, n)
    await v.page.evaluate(() => void ((window as any).__searched = 0))
    await built(v, () => retype(v, 'Paragraph 20 of', 'Paragraph twenty of'))
    await status(v)
    await settled(v)
    const searched = await v.page.evaluate(() => (window as any).__searched as number)
    expect(searched).toBeGreaterThanOrEqual(n)
    expect(searched).toBeLessThan(n + 10)
  })
})

describe('what is open beside a diagram', () => {
  test('the comments panel stays open over a diagram built again', async () => {
    const v = await open('flowchart LR\n  A --> B\n', 'a.mmd')
    await pane(v)
    await v.page.getByTestId('de-comments-toggle').click()
    await built(v, () => retype(v, 'A --> B', 'A --> C'))
    expect(await v.page.getByTestId('de-comments-toggle').getAttribute('aria-pressed')).toBe('true')
  })
})

describe('the name of a text file is kept (#839)', () => {
  const rename = async (v: Viewer, to: string) => {
    await v.menu('Rename…')
    await v.page.locator('.de-dialog input').fill(to)
    await v.page.keyboard.press('Enter')
  }
  const savedFile = async (v: Viewer) => {
    const n = (await v.events('save')).length
    await v.menu('Save')
    const e = await v.waitEvent('save', n + 1)
    return { name: e.name as string, bytes: Buffer.from(e.b64 as string, 'base64') }
  }

  for (const [name, text, renamed] of [
    ['notes.markdown', 'hello\n', 'Report.markdown'],
    ['a.mdown', 'hello\n', 'Report.mdown'],
    ['page.htm', '<p>hello</p>\n', 'Report.htm'],
    ['page.xhtml', '<p>hello</p>\n', 'Report.xhtml'],
    ['a.md', 'hello\n', 'Report.md'],
  ]) {
    test(name!, async () => {
      // (`.mdown` is told by the type the file comes with)
      const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true }, { setup: (x) => x.page.addInitScript(gate) })
      await v.page.evaluate(([t, n]) => window.__setProps({ src: new Blob([t!], n!.endsWith('.mdown') ? { type: 'text/markdown' } : {}), name: n! }), [text!, name!])
      await v.page.locator('.de-page-inner', { hasText: 'hello' }).waitFor()
      await pane(v)
      await built(v, () => retype(v, 'hello', 'hello there'))
      expect(await v.title()).toBe(name!)
      expect((await savedFile(v)).name).toBe(name!)
      expect((await v.download(() => v.page.locator('.de-src-head button[title^="Download"]').click())).name).toBe(name!)
      await rename(v, 'Report')
      expect(await v.title()).toBe(renamed!)
      expect((await v.events('rename')).at(-1)!.name).toBe(renamed!)
      expect((await savedFile(v)).name).toBe(renamed!)
    })
  }

  test('an extension typed: of the same format it is taken, the Office one is not doubled', async () => {
    const v = await open('hello\n', 'notes.markdown')
    for (const [typed, name] of [['Plan.md', 'Plan.md'], ['Plan.docx', 'Plan.md'], ['Plan.MD', 'Plan.MD'], ['v1.2', 'v1.2.MD']]) {
      await rename(v, typed!)
      expect([typed, await v.title(), (await v.events('rename')).at(-1)!.name]).toEqual([typed, name, name])
    }
  })

  for (const [name, text] of [
    ['logo.svgz', '<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"/>\n'],
    ['notes.md.gz', 'hello\n'],
    ['main.py.gz', 'print(1)\n'],
  ]) {
    test(`${name}: saved under its name, compressed`, async () => {
      const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
      await v.page.evaluate(
        async ([t, n]) => window.__setProps({ src: await new Response(new Blob([t!]).stream().pipeThrough(new CompressionStream('gzip'))).blob(), name: n! }),
        [text!, name!],
      )
      await v.page.waitForFunction((n) => window.__events.filter((e) => e.type === 'load').length > 1 && document.querySelector('.de-bar .de-title')?.textContent === n, name!)
      const saved = await savedFile(v)
      expect(saved.name).toBe(name!)
      expect(gunzipSync(saved.bytes).toString()).toBe(text!)
      await rename(v, 'Report')
      expect((await v.events('rename')).at(-1)!.name).toBe('Report' + name!.slice(name!.indexOf('.')))
    })
  }

  test('a name without an extension, and a new name from the host during the preview: as before', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true }, { setup: (x) => x.page.addInitScript(gate) })
    await v.page.evaluate(() => window.__setProps({ src: new Blob(['hello\n'], { type: 'text/markdown' }), name: 'notes' }))
    await v.page.locator('.de-page-inner', { hasText: 'hello' }).waitFor()
    await pane(v)
    await built(v, () => retype(v, 'hello', 'hello there'))
    expect(await v.title()).toBe('notes')
    expect((await savedFile(v)).name).toBe('notes.md')
    await v.page.evaluate(() => window.__setProps({ name: 'other.markdown' }))
    await v.page.waitForFunction(() => document.querySelector('.de-bar .de-title')?.textContent === 'other.markdown')
    expect((await savedFile(v)).name).toBe('other.markdown')
  })

  for (const [when, first] of [
    ['before the first preview', false],
    ['over a preview', true],
  ] as const) {
    test(`a new name from the host between a key in the pane and the preview, ${when}, is kept (#1169)`, async () => {
      const v = await open('hello\n', 'a.md')
      await pane(v)
      if (first) await built(v, () => retype(v, 'hello', 'hello one'))
      // the key and the new name in one task of the page: the preview's time cannot come between them
      await built(v, () =>
        input(v).evaluate((el: HTMLTextAreaElement) => {
          Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value')!.set!.call(el, 'typed\n')
          el.dispatchEvent(new Event('input', { bubbles: true }))
          window.__setProps({ name: 'other.markdown' })
        }),
      )
      await v.page.locator('.de-page-inner', { hasText: 'typed' }).waitFor()
      expect(await v.title()).toBe('other.markdown')
      expect((await savedFile(v)).name).toBe('other.markdown')
    })
  }
})

describe('the pane says so while the page holds what its source does not (#1177)', () => {
  const stale = (v: Viewer) => v.page.locator('.de-src-notice', { hasText: 'Changes made in the document are not in this source' })
  const toggle = (v: Viewer) => v.page.getByTestId('de-code-toggle').click()
  /** types at the end of the page, which takes keys again once the pane is closed */
  const typeOnPage = async (v: Viewer, text: string) => {
    await v.page.locator('.de-page-inner').click({ position: { x: 100, y: 100 } })
    await v.page.keyboard.press('ControlOrMeta+End')
    await v.page.keyboard.type(text)
    await v.page.locator('.de-page-inner', { hasText: text }).waitFor()
  }

  for (const [name, text, from, to] of [
    ['a.mmd', 'flowchart LR\n  A --> B\n', '--> B', '--> C'],
    ['a.dot', 'digraph { a -> b }\n', 'a -> b', 'a -> c'],
  ]) {
    test(`${name}: typed on the page after the source was edited, saved, and typed again`, async () => {
      const v = await open(text!, name!)
      await pane(v)
      await built(v, () => retype(v, from!, to!))
      // the page is built from this source: nothing to lose
      expect(await stale(v).count()).toBe(0)
      await toggle(v)
      await pane(v)
      expect(await stale(v).count()).toBe(0)
      await toggle(v)
      await typeOnPage(v, 'typed here')
      await pane(v)
      await stale(v).waitFor()
      // saved, the page still holds what the source does not
      await v.menu('Save')
      await v.waitEvent('save')
      await toggle(v)
      await pane(v)
      await stale(v).waitFor()
      // the source edited: the page is built from it, and they agree
      await built(v, () => retype(v, to!, from!))
      expect(await stale(v).count()).toBe(0)
      expect(await v.page.locator('.de-page-inner').innerText()).not.toContain('typed here')
    })
  }

  test('a comment made beside the source is something to lose too; none is taken while the page is older than it', async () => {
    // (a text that is not drawn has a page of words, to be commented on)
    const v = await open('flowchort LR\n  A --> B\n', 'a.mmd', { comments: { user: { name: 'Ann' } } })
    await pane(v)
    await hold(v, 'open')
    await retype(v, '--> B', '--> C')
    await v.page.waitForFunction(() => (window as any).__held.length === 1)
    await v.page.getByTestId('de-comments-toggle').click()
    await v.page.locator('.de-cm-panel').waitFor()
    expect(await v.page.locator('.de-cm-new').count()).toBe(0)
    await v.page.evaluate(() => (window as any).__release())
    await v.page.locator('.de-page-inner', { hasText: 'A --> C' }).waitFor()
    await v.page.locator('.de-cm-new').waitFor()
    // (the page takes no typing beside its source: the words are selected as a reader selects them)
    await v.page.locator('.de-page-inner span', { hasText: 'flowchort' }).first().click({ clickCount: 3 })
    await v.page.locator('.de-cm-new').click()
    expect(await stale(v).count()).toBe(0)
    await v.page.keyboard.type('note')
    await v.page.keyboard.press('Enter')
    await v.page.locator('.de-cm-card[data-thread]').waitFor()
    await stale(v).waitFor()
  })

  for (const [name, text] of [
    ['a.md', 'alpha\n'],
    ['a.html', '<p>alpha</p>\n'],
  ]) {
    test(`${name}: where no text can be made of the page, the older one is shown as older, and Save keeps the page`, async () => {
      const v = await open(text!, name!)
      await typeOnPage(v, ' typed')
      // (the text of the page is read again by the worker before it is used: that call cannot be made)
      await v.page.evaluate((method) => {
        const post = Worker.prototype.postMessage
        ;(window as any).__mend = () => void (Worker.prototype.postMessage = post)
        Worker.prototype.postMessage = function (this: Worker, ...args: unknown[]) {
          if ((args[0] as { method?: string }).method === method) throw new Error('refused')
          post.apply(this, args as [unknown])
        }
      }, 'text.reread')
      await pane(v)
      await stale(v).waitFor()
      expect(await input(v).inputValue()).toBe(text!)
      await v.page.evaluate(() => (window as any).__mend())
      await v.menu('Save')
      expect(Buffer.from((await v.waitEvent('save')).b64 as string, 'base64').toString()).toContain('alpha typed')
      // the text made of the page is in the pane: they agree again, and nothing is said
      await v.page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>('[data-testid=de-source-input]')!.value.includes('typed'))
      expect(await stale(v).count()).toBe(0)
    })
  }
})

describe('a source that cannot be drawn', () => {
  const src = (v: Viewer) => v.page.locator('.de-page-inner img').getAttribute('src')
  test('a diagram that does not parse keeps the last picture, and the pane says why; closed, the page shows the text as it is', async () => {
    const v = await open('flowchart LR\n  A --> B\n', 'a.mmd')
    await pane(v)
    const picture = await src(v)
    await hold(v, 'open')
    await retype(v, 'flowchart', 'flowchort')
    await release(v)
    await v.page.locator('.de-src-notice', { hasText: 'Mermaid diagram not drawn:' }).waitFor()
    expect(await src(v)).toBe(picture!)
    expect(await focused(v)).toBe('de-source-input')
    // drawn again: shown, and nothing more is said
    await built(v, () => retype(v, 'flowchort LR\n  A --> B', 'flowchart LR\n  A --> C'))
    expect(await v.page.locator('.de-src-notice').count()).toBe(0)
    expect(await src(v)).not.toBe(picture)
    await retype(v, 'flowchart', 'flowchort')
    await v.page.locator('.de-src-notice').waitFor()
    await v.page.getByTestId('de-code-toggle').click()
    await v.page.locator('.de-page-inner', { hasText: 'Mermaid diagram not drawn:' }).waitFor()
  })

  for (const [name, good, bad] of [
    ['a.mmd', 'flowchart LR\n  A[oldtext] --> B\n', 'flowchort LR\n  A[newtext] --> B\n'],
    ['a.svg', '<svg xmlns="http://www.w3.org/2000/svg" width="80" height="20"><text y="15">oldtext</text></svg>\n', '<svgx>newtext</svgx>\n'],
  ]) {
    test(`${name} with its last picture kept: everything made of it is made of the text as typed`, async () => {
      const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true, controller: true }, { setup: (x) => x.page.addInitScript(gate) })
      await openText(v, good, name)
      await pane(v)
      await input(v).fill(bad)
      await v.page.locator('.de-src-notice').waitFor()
      expect(await v.page.locator('.de-page-inner img, [data-testid=de-picture] img').count()).toBe(1)
      // what reaches the print frame is recorded
      await v.page.evaluate(() => {
        const printed: string[] = ((window as any).__printed = [])
        new MutationObserver((ms) => {
          for (const n of ms.flatMap((m) => [...m.addedNodes])) {
            if ((n as HTMLElement).tagName !== 'IFRAME') continue
            const w = (n as HTMLIFrameElement).contentWindow!
            w.print = () => void printed.push(w.document.body.innerText + (w.document.querySelector('img') ? ' [picture]' : ''))
            w.document.execCommand = () => false
          }
        }).observe(document.body, { childList: true })
      })
      const run = (id: string) => v.page.evaluate((i) => void window.__ctl.fileAction(i), id)
      const downloaded = async (id: string) => {
        const [d] = await Promise.all([v.page.waitForEvent('download'), run(id)])
        return readFileSync(await d.path())
      }
      const typedText = (s: string) => {
        expect(s).toContain('not drawn:')
        expect(s).toContain('newtext')
        expect(s).not.toContain('oldtext')
        expect(s).not.toContain('[picture]')
        expect(s).not.toContain('<img')
      }
      for (const [i, id] of ['print', 'pdf'].entries()) {
        await run(id)
        await v.page.waitForFunction((n) => (window as any).__printed.length > n, i)
        typedText(await v.page.evaluate(() => (window as any).__printed.at(-1) as string))
      }
      // (the page's text is in the file escaped)
      for (const id of ['html', 'text:txt']) typedText((await downloaded(id)).toString())
      expect((await docxParas(await downloaded('original'))).map(paraText).join('\n')).toContain('newtext')
      await v.page.evaluate(() => window.__ctl.save())
      const saved = Buffer.from((await v.waitEvent('save')).b64 as string, 'base64')
      if (name.endsWith('.svg')) expect(saved.toString()).toBe(bad)
      else expect((await docxParas(saved)).map(paraText).join('\n')).toContain('newtext')
    })
  }

  test('text no document can be built from: the text exported is the text as typed, under the reason', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true, controller: true }, { setup: (x) => x.page.addInitScript(gate) })
    await openText(v, 'oldtext\n', 'a.md')
    await pane(v)
    await input(v).fill('newtext\0\0\0\0\0\0\n')
    await v.page.locator('.de-src-notice', { hasText: 'not a text file' }).waitFor()
    const [d] = await Promise.all([v.page.waitForEvent('download'), v.page.evaluate(() => void window.__ctl.fileAction('text:txt'))])
    const text = readFileSync(await d.path()).toString()
    expect(text).toContain('not a text file')
    expect(text).toContain('newtext')
    expect(text).not.toContain('oldtext')
  })

  test('the page and the pane stay, with what was typed, and the pane says why', async () => {
    const v = await open('hello\n', 'a.md')
    await pane(v)
    await caretAfter(v, 'hello')
    await v.page.keyboard.insertText('\0\0\0\0\0\0')
    await v.page.locator('.de-src-notice', { hasText: 'not a text file' }).waitFor()
    expect(await v.page.locator('.de-page-inner').innerText()).toContain('hello')
    expect(await input(v).inputValue()).toBe('hello\0\0\0\0\0\0\n')
    expect((await v.events('error')).at(-1)!.message).toContain('not a text file')
    await built(v, () => input(v).fill('hello again\n'))
    expect(await v.page.locator('.de-src-notice').count()).toBe(0)
  })
})

describe('the pane closed over a page no document could be built for', () => {
  const NULS = '\0\0\0\0\0\0'
  const banner = (v: Viewer) => v.page.locator('.de-src-notice')
  const close = (v: Viewer) => v.page.getByTestId('de-code-toggle').click()
  async function broken() {
    const v = await open('hello\n', 'a.md')
    await pane(v)
    await input(v).fill('hello' + NULS + '\n')
    await v.page.locator('.de-src-notice', { hasText: 'not a text file' }).waitFor()
    return v
  }

  test('the page says why for as long as it is held', async () => {
    const v = await broken()
    await close(v)
    await banner(v).filter({ hasText: 'earlier text of the source' }).waitFor()
    expect(await banner(v).innerText()).toContain('not a text file')
    await pane(v)
    await built(v, () => input(v).fill('hello again\n'))
    await close(v)
    expect(await banner(v).count()).toBe(0)
  })

  test('corrected and closed before the build: the old error is not told of the new text', async () => {
    const v = await broken()
    await hold(v, 'open')
    await input(v).fill('hello again\n')
    await close(v)
    expect(await banner(v).count()).toBe(0)
    await release(v)
    await v.page.locator('.de-page-inner', { hasText: 'hello again' }).waitFor()
    expect(await banner(v).count()).toBe(0)
  })

  test('typed on and closed, still wrong: the page says so once that was tried', async () => {
    const v = await broken()
    await hold(v, 'open')
    await input(v).fill('hello more' + NULS + '\n')
    await close(v)
    expect(await banner(v).count()).toBe(0)
    await release(v)
    await banner(v).filter({ hasText: 'not a text file' }).waitFor()
  })
})

for (const [name, text] of [
  ['flow.mmd.gz', 'flowchart LR\n  A --> B\n'],
  ['flow.puml.gz', '@startuml\nA -> B\n@enduml\n'],
  ['flow.gv.gz', 'digraph { a -> b }\n'],
]) {
  test(`${name}: the pane downloads it under its own name, Save writes flow.docx`, async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true, controller: true }, { setup: (x) => x.page.addInitScript(gate) })
    await v.page.evaluate(
      async ([t, n]) => window.__setProps({ src: await new Response(new Blob([t!]).stream().pipeThrough(new CompressionStream('gzip'))).blob(), name: n! }),
      [text!, name!],
    )
    await v.page.waitForFunction((n) => document.querySelector('.de-bar .de-title')?.textContent === n, name!)
    await v.page.locator('.de-page-inner img').first().waitFor()
    await pane(v)
    const d = await v.download(() => v.page.locator('.de-src-head button[title^="Download"]').click())
    expect(d.name).toBe(name!)
    await v.page.evaluate(() => window.__ctl.save())
    expect((await v.waitEvent('save')).name).toBe('flow.docx')
  })
}

describe('another document from the host while an edited preview is shown', () => {
  const beta = "new Blob(['beta\\n'])"
  /** a.md of the host, typed into in the pane, its preview shown and not saved */
  async function typed() {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true, controller: true }, { setup: (x) => x.page.addInitScript(gate) })
    await v.page.evaluate(() => {
      const w = window as any
      w.__A = new Blob(['alpha\n'])
      window.__setProps({ src: w.__A, name: 'a.md' })
    })
    await v.page.locator('.de-page-inner', { hasText: 'alpha' }).waitFor()
    await pane(v)
    await built(v, () => input(v).fill('alpha typed\n'))
    return v
  }
  const host = (v: Viewer, js: string) => v.page.evaluate(js)
  /** the document shown is b.md with `text`, and that is what Save and the controller write */
  async function shows(v: Viewer, name: string, text: string) {
    await v.page.waitForFunction(([n, t]) => document.querySelector('.de-bar .de-title')?.textContent === n && (document.querySelector('[data-testid=de-source-input]') as HTMLTextAreaElement | null)?.value === t, [name, text])
    await v.page.locator('.de-page-inner', { hasText: text.trim() }).waitFor()
    expect(await v.page.locator('.de-page-inner').innerText()).not.toContain('typed')
    const n = (await v.events('save')).length
    await v.page.evaluate(() => window.__ctl.save())
    const e = await v.waitEvent('save', n + 1)
    expect([e.name, Buffer.from(e.b64 as string, 'base64').toString()]).toEqual([name, text])
    // (as with any other change of `src`: the host is told nothing is unsaved, and nobody is asked)
    expect((await v.events('dirty')).map((x) => x.dirty)).toEqual([true, false])
    expect(await v.page.locator('.de-dialog').count()).toBe(0)
  }

  test('src and name in one render', async () => {
    const v = await typed()
    await host(v, `window.__setProps({ src: ${beta}, name: 'b.md' })`)
    await shows(v, 'b.md', 'beta\n')
  })
  test('src in one render, name in the next', async () => {
    const v = await typed()
    await host(v, `window.__setProps({ src: ${beta} })`)
    await host(v, `window.__setProps({ name: 'b.md' })`)
    await shows(v, 'b.md', 'beta\n')
  })
  test('name first', async () => {
    const v = await typed()
    await host(v, `window.__setProps({ name: 'b.md' })`)
    await v.page.waitForFunction(() => document.querySelector('.de-bar .de-title')?.textContent === 'b.md')
    await host(v, `window.__setProps({ src: ${beta} })`)
    await shows(v, 'b.md', 'beta\n')
  })
  test('another src under the same name', async () => {
    const v = await typed()
    await host(v, `window.__setProps({ src: ${beta} })`)
    await shows(v, 'a.md', 'beta\n')
  })
  test('src set back to the old one: the file as the host has it, not what was typed over it', async () => {
    const v = await typed()
    await host(v, `window.__setProps({ src: ${beta}, name: 'b.md' })`)
    await v.page.locator('.de-page-inner', { hasText: 'beta' }).waitFor()
    await host(v, `window.__setProps({ src: window.__A, name: 'a.md' })`)
    await shows(v, 'a.md', 'alpha\n')
  })
  test('a key typed just before the switch builds nothing over the new file', async () => {
    const v = await typed()
    await v.page.evaluate(() => {
      const el = document.querySelector<HTMLTextAreaElement>('[data-testid=de-source-input]')!
      el.focus()
      document.execCommand('insertText', false, 'late ')
      window.__setProps({ src: new Blob(['beta\n']), name: 'b.md' })
    })
    await v.page.waitForTimeout(800)
    await shows(v, 'b.md', 'beta\n')
  })
  test('a new file that is slow to come: Save writes nothing meanwhile', async () => {
    const v = await typed()
    let answer = () => {}
    const held = new Promise<void>((r) => (answer = r))
    await v.page.route('**/gen/b.md', async (route) => {
      await held
      await route.fulfill({ body: 'beta\n', contentType: 'text/markdown' })
    })
    await host(v, `window.__setProps({ src: 'gen/b.md', name: 'b.md' })`)
    await v.page.waitForFunction(() => !document.querySelector('[data-testid=de-source-input]') && !document.querySelector('.de-page-inner'))
    await v.page.evaluate(() => window.__ctl.save())
    await v.page.keyboard.press('ControlOrMeta+s')
    expect(await v.events('save')).toEqual([])
    answer()
    await shows(v, 'b.md', 'beta\n')
  })
  test('a new file that does not open: nothing of the old one is left to save', async () => {
    const v = await typed()
    await host(v, `window.__setProps({ src: new Blob([new Uint8Array(64)]), name: 'b.md' })`)
    await v.page.locator('.de-error').waitFor()
    await v.page.evaluate(() => window.__ctl.save())
    expect(await v.events('save')).toEqual([])
    expect(await v.title()).toBe('b.md')
  })
  test('a file opened from the File menu keeps its name, edited in the pane or not; another src takes its place', async () => {
    const v = await typed()
    await v.chooseFile(
      async () => {
        await v.page.evaluate(() => window.__ctl.fileAction('open'))
      },
      { name: 'mine.md', mimeType: 'text/markdown', buffer: Buffer.from('gamma\n') },
    )
    await v.page.locator('.de-dialog button', { hasText: 'Continue' }).click()
    await v.page.locator('.de-page-inner', { hasText: 'gamma' }).waitFor()
    await built(v, () => input(v).fill('gamma typed\n'))
    await host(v, `window.__setProps({ name: 'renamed.md' })`)
    await v.page.waitForTimeout(300)
    expect(await v.title()).toBe('mine.md')
    await host(v, `window.__setProps({ src: ${beta}, name: 'b.md' })`)
    await v.page.waitForFunction(() => document.querySelector('.de-bar .de-title')?.textContent === 'b.md')
    await v.page.locator('.de-page-inner', { hasText: 'beta' }).waitFor()
  })
  test('the element: `file` set, then the name attribute', async () => {
    const v = await viewer({}, { page: 'embed.html' })
    const set = (text: string, name: string) =>
      v.page.evaluate(([t, n]) => {
        const wc = document.getElementById('wc') as HTMLElement & { file: Blob }
        wc.setAttribute('save', 'true')
        wc.setAttribute('editable', '')
        wc.file = new Blob([t!])
        wc.setAttribute('name', n!)
      }, [text, name])
    const wc = v.page.locator('#wc')
    await set('alpha\n', 'a.md')
    await wc.locator('.de-page-inner', { hasText: 'alpha' }).waitFor()
    await wc.getByTestId('de-code-toggle').click()
    await wc.getByTestId('de-source-input').fill('alpha typed\n')
    await wc.locator('.de-page-inner', { hasText: 'alpha typed' }).waitFor()
    await set('beta\n', 'b.md')
    await wc.locator('.de-page-inner', { hasText: 'beta' }).waitFor()
    const file = await v.download(() => v.page.evaluate(() => void (document.getElementById('wc') as any).controller.save()))
    expect([file.name, file.text, await wc.locator('.de-title').innerText()]).toEqual(['b.md', 'beta\n', 'b.md'])
  })
})

test('Home and End on a Mac go to the ends of the line, and the pane does not leave it (#1163)', async () => {
  const v = await viewer({ src: 'samples/sample.docx', editable: true }, { setup: (x) => x.ctx.addInitScript(() => Object.defineProperty(Navigator.prototype, 'platform', { get: () => 'MacIntel' })) })
  const lines = Array.from({ length: 300 }, (_, i) => `// line ${i} ` + 'word '.repeat(i === 150 ? 200 : 3))
  await v.page.evaluate((t) => window.__setProps({ src: new Blob([t]), name: 'long.ts' }), lines.join('\n'))
  await input(v).waitFor()
  const start = lines.slice(0, 150).join('\n').length + 1
  const end = start + lines[150].length
  await input(v).evaluate((el: HTMLTextAreaElement, at) => {
    el.focus()
    el.setSelectionRange(at, at)
    el.closest('.de-src-scroll')!.scrollTop = 2400
  }, start + 20)
  await v.page.waitForTimeout(200)
  const at = () => input(v).evaluate((el: HTMLTextAreaElement) => [el.selectionStart, el.selectionEnd, el.closest('.de-src-scroll')!.scrollTop, el.closest('.de-src-scroll')!.scrollLeft > 0])
  for (const [key, from, to, across] of [
    ['End', end, end, true],
    ['Home', start, start, false],
    ['Shift+End', start, end, true],
    ['Shift+Home', start, start, false],
  ] as const) {
    await v.page.keyboard.press(key)
    await v.page.waitForTimeout(100)
    expect([key, ...(await at())]).toEqual([key, from, to, 2400, across])
  }
  expect(v.errors).toEqual([])
})

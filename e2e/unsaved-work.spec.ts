/**
 * Work that is stored nowhere else (unsaved edits, operations a room has not acknowledged) is not taken away without
 * the user or the host having agreed: a prop change (#421), a dropped file (#412), leaving the page, `save()` (#426),
 * read-only with a menu open (#426).
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import type { ViewerState } from '../src'
import { docxBlocks, openFile, PNG, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

declare global {
  interface Window {
    /** the host's `onSave` of a test: each call waits to be let through, or refused */
    __saves: { name: string; size: number; done: (error?: string) => void }[]
    /** what became of each `save()` of a test, by its order */
    __said: string[]
    /** pages that listen for leaving now */
    __leaving: number
  }
}

const state = (v: Viewer) => v.page.evaluate(() => window.__ctl.snapshot()) as Promise<ViewerState>
const until = (v: Viewer, check: string) => v.page.waitForFunction(`(() => { const s = window.__ctl.snapshot(); return ${check} })()`, null, { timeout: 15_000 })
const setProps = (v: Viewer, p: Record<string, unknown>) => v.page.evaluate((p) => window.__setProps(p), p)
const loads = async (v: Viewer) => (await v.events('load')).length

/** counts the `beforeunload` listeners the window has, from the start of the page */
const countLeaving = (v: Viewer) =>
  v.page.addInitScript(() => {
    const on = new Set<unknown>()
    const add = window.addEventListener.bind(window)
    const remove = window.removeEventListener.bind(window)
    window.__leaving = 0
    window.addEventListener = ((type: string, fn: EventListener, o?: boolean) => {
      if (type === 'beforeunload') window.__leaving = on.add(fn).size
      add(type, fn, o)
    }) as typeof window.addEventListener
    window.removeEventListener = ((type: string, fn: EventListener, o?: boolean) => {
      if (type === 'beforeunload' && on.delete(fn)) window.__leaving = on.size
      remove(type, fn, o)
    }) as typeof window.removeEventListener
  })
/** whether leaving the page now would be asked about */
const asksToStay = (v: Viewer) => v.page.evaluate(() => !window.dispatchEvent(new Event('beforeunload', { cancelable: true })))
const listening = (v: Viewer) => v.page.evaluate(() => window.__leaving)

const sheet = (params: Record<string, string | boolean> = {}, setup?: (v: Viewer) => Promise<unknown>) => viewer({ src: 'samples/sample.xlsx', editable: true, controller: true, ...params }, { setup })

async function typed(v: Viewer, ref = 'A1', text = 'UNSAVED') {
  await v.typeCell(ref, text)
  await v.waitShown(ref, text)
  await until(v, 's.dirty')
}

interface Dropped {
  name: string
  type: string
  bytes: Buffer
}
const picture: Dropped = { name: 'dot.png', type: 'image/png', bytes: PNG }
const workbook = (name = 'other.xlsx'): Dropped => ({ name, type: '', bytes: readFileSync(`${SAMPLES}/sample.xlsx`) })

/** a drag event with files (or text), sent to what is at the point, as the browser's own would be */
function drag(v: Viewer, type: 'dragover' | 'drop', at: { x: number; y: number }, files: Dropped[] | string) {
  return v.page.evaluate(
    ([type, at, files]) => {
      const data = new DataTransfer()
      if (typeof files === 'string') data.setData('text/plain', files)
      else for (const f of files) data.items.add(new File([Uint8Array.from(atob(f.b64), (c) => c.charCodeAt(0))], f.name, { type: f.type }))
      const e = new DragEvent(type, { bubbles: true, cancelable: true, composed: true, clientX: at.x, clientY: at.y, dataTransfer: data })
      // (a constructed transfer does not keep what is set on it)
      let effect = 'unset'
      Object.defineProperty(e.dataTransfer, 'dropEffect', { get: () => effect, set: (v) => (effect = v) })
      let target = document.elementFromPoint(at.x, at.y)!
      while (target.shadowRoot) target = target.shadowRoot.elementFromPoint(at.x, at.y)!
      target.dispatchEvent(e)
      return { prevented: e.defaultPrevented, effect }
    },
    [type, at, typeof files === 'string' ? files : files.map((f) => ({ name: f.name, type: f.type, b64: f.bytes.toString('base64') }))] as const,
  )
}
async function centre(v: Viewer, selector: string) {
  const b = (await v.page.locator(selector).first().boundingBox())!
  return { x: b.x + b.width / 2, y: b.y + Math.min(b.height / 2, 200) }
}

/** `onSave` that waits: `__saves[i].done()` stores it, `done('why')` refuses it */
const heldSave = (v: Viewer) =>
  v.page.evaluate(() => {
    window.__saves = []
    window.__said = []
    window.__setProps({
      onSave: (blob: Blob, name: string) =>
        new Promise<void>((ok, no) => {
          window.__saves.push({ name, size: blob.size, done: (error) => (error ? no(new Error(error)) : ok()) })
        }),
    })
  })
/** `controller.save()`, its outcome written to `__said` */
const callSave = (v: Viewer) =>
  v.page.evaluate(() => {
    const i = window.__said.push('waiting') - 1
    window.__ctl.save().then(
      () => (window.__said[i] = 'stored'),
      (e: Error) => (window.__said[i] = e.message),
    )
  })
const saves = (v: Viewer, n: number) => v.page.waitForFunction((n) => window.__saves.length >= n, n)
const letSave = (v: Viewer, i: number, error?: string) => v.page.evaluate(([i, error]) => window.__saves[i].done(error), [i, error] as const)
/** what the calls said, once no more than `waiting` of them wait */
const said = async (v: Viewer, waiting = 0) => {
  await v.page.waitForFunction((n) => window.__said.filter((x) => x === 'waiting').length <= n, waiting, { timeout: 15_000 }).catch(() => {})
  // (one that settles too early would by then)
  await v.page.waitForTimeout(150)
  return v.page.evaluate(() => window.__said)
}

describe('a prop change keeps the open document (#421)', () => {
  test('a new name, headers, language or worker reads nothing again; the name is the label', async () => {
    const v = await sheet({ onSave: true })
    await typed(v)
    await setProps(v, { name: 'renamed.xlsx' })
    await setProps(v, { headers: { Authorization: 'Bearer 2' } })
    await setProps(v, { language: 'python' })
    await v.page.evaluate(() => window.__setProps({ worker: () => new Worker('/nowhere.js') }))
    await v.page.evaluate(() => window.__setProps({ worker: () => new Worker('/nowhere.js') }))
    await v.page.waitForTimeout(800)
    expect(await loads(v)).toBe(1)
    expect(await v.shown('A1')).toBe('UNSAVED')
    expect((await state(v)).dirty).toBe(true)
    expect(await v.title()).toBe('renamed.xlsx')
    expect((await v.save()).name).toBe('renamed.xlsx')
    expect(v.errors).toEqual([])
  })

  test('after File > Rename, the host giving the name back reads nothing again, and a later name of the host wins', async () => {
    const v = await sheet({ onSave: true })
    await typed(v)
    await v.menu('Rename…')
    await v.page.locator('.de-dialog input').fill('mine')
    await v.page.keyboard.press('Enter')
    await v.waitEvent('rename')
    await setProps(v, { name: 'mine.xlsx' })
    await v.page.waitForTimeout(500)
    expect(await loads(v)).toBe(1)
    expect(await v.shown('A1')).toBe('UNSAVED')
    expect(await v.title()).toBe('mine.xlsx')
    await setProps(v, { name: 'theirs.xlsx' })
    await v.page.waitForTimeout(200)
    expect(await v.title()).toBe('theirs.xlsx')
    expect((await v.save()).name).toBe('theirs.xlsx')
  })

  test('an inline worker does not restart a load under way', async () => {
    let fetched = 0
    const v = await viewer(
      { src: 'held/a.xlsx', controller: true },
      {
        wait: false,
        setup: (v) =>
          v.page.route('**/held/*', async (r) => {
            fetched++
            await new Promise((ok) => setTimeout(ok, 1200))
            await r.fulfill({ body: workbook().bytes }).catch(() => {})
          }),
      },
    )
    await v.page.waitForTimeout(400)
    for (let i = 0; i < 4; i++) {
      await v.page.evaluate(() => window.__setProps({ worker: () => new Worker('/nowhere.js'), headers: { a: String(Math.random()) } }))
      await v.page.waitForTimeout(100)
    }
    await v.waitEvent('load')
    // (a range request per block would count too: one load asks for the file once)
    expect(fetched).toBe(1)
  })

  test('a document that failed to open is opened again with a new token', async () => {
    const v = await viewer(
      { src: 'locked-out/a.xlsx' },
      {
        wait: false,
        setup: (v) => v.page.route('**/locked-out/*', (r) => (r.request().headers().authorization === 'good' ? r.fulfill({ body: workbook().bytes }) : r.fulfill({ status: 401, body: '' }))),
      },
    )
    await v.waitEvent('error')
    await setProps(v, { headers: { Authorization: 'good' } })
    await v.waitEvent('load')
    await v.page.locator('.de-grid').waitFor()
  })

  test('a name that brings its extension while the file is loading opens it as that', async () => {
    const v = await viewer(
      { src: 'held/42' },
      {
        wait: false,
        setup: (v) =>
          v.page.route('**/held/*', async (r) => {
            await new Promise((ok) => setTimeout(ok, 800))
            await r.fulfill({ body: 'a,b\n1,2\n' }).catch(() => {})
          }),
      },
    )
    await v.page.waitForTimeout(200)
    await setProps(v, { name: 'data.csv' })
    expect((await v.waitEvent('load')).kind).toBe('xlsx')
  })

  test('another language for an open source file is taken without reading it again, the edit kept', async () => {
    const v = await viewer({ src: 'samples/sample.ts', editable: true, onSave: true })
    await v.page.locator('[data-testid=de-code] textarea').fill('x = 1')
    await setProps(v, { language: 'python' })
    await v.page.waitForTimeout(500)
    expect(await loads(v)).toBe(1)
    expect(await v.page.locator('[data-testid=de-code] textarea').inputValue()).toBe('x = 1')
    await v.menu('Document details')
    expect(await v.page.locator('.de-dialog').innerText()).toContain('Python')
  })

  test('a language for a text file open as text: a source file only while it has not been edited', async () => {
    const text = (v: Viewer) => v.page.route('**/note/*', (r) => r.fulfill({ body: 'x = 1\n', contentType: 'text/plain' }))
    const clean = await viewer({ src: 'note/a.txt', editable: true }, { setup: text })
    await setProps(clean, { language: 'python' })
    await clean.page.locator('[data-testid=de-code]').waitFor()
    const v = await viewer({ src: 'note/a.txt', editable: true }, { setup: text })
    await v.selectText('x = 1', 'end')
    await v.page.keyboard.type('!')
    await setProps(v, { language: 'python' })
    await v.page.waitForTimeout(600)
    expect(await loads(v)).toBe(1)
    expect(await v.pagesText()).toContain('x = 1!')
  })
})

describe('a dropped file (#412)', () => {
  test('a file dragged over the viewer never replaces the page; view only shows that nothing is done', async () => {
    const v = await sheet({ editable: false, allowOpen: false })
    for (const sel of ['.de-bar .de-title', '.de-grid']) {
      const at = await centre(v, sel)
      expect(await drag(v, 'dragover', at, [workbook()])).toEqual({ prevented: true, effect: 'none' })
      expect((await drag(v, 'drop', at, [workbook()])).prevented).toBe(true)
    }
    await v.page.waitForTimeout(400)
    expect(await loads(v)).toBe(1)
    expect(await v.page.locator('.de-dialog').count()).toBe(0)
  })

  test('text dragged is left alone, and so is a file the host took or stopped', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true })
    const at = await centre(v, '.de-pages')
    expect((await drag(v, 'dragover', at, 'words')).prevented).toBe(false)
    expect((await drag(v, 'drop', at, 'words')).prevented).toBe(false)
    await v.page.evaluate(() => document.getElementById('root')!.addEventListener('dragover', (e) => e.stopPropagation()))
    expect(await drag(v, 'dragover', at, [picture])).toEqual({ prevented: false, effect: 'unset' })
    await v.page.evaluate(() => document.getElementById('root')!.addEventListener('drop', (e) => e.preventDefault()))
    const images = await v.page.locator('.de-pages img').count()
    await drag(v, 'drop', at, [picture])
    await v.page.waitForTimeout(400)
    expect(await v.page.locator('.de-pages img').count()).toBe(images)
  })

  test('a picture dropped on a document is inserted where it was dropped', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    const before = await docxBlocks(readFileSync(`${SAMPLES}/sample.docx`))
    const at = await v.page.evaluate(() => {
      const walker = document.createTreeWalker(document.querySelector('.de-pages')!, NodeFilter.SHOW_TEXT)
      for (let n = walker.nextNode(); n; n = walker.nextNode()) {
        const i = n.textContent!.indexOf('Highlights')
        if (i < 0) continue
        const r = document.createRange()
        r.setStart(n, i)
        r.setEnd(n, i + 1)
        const b = r.getBoundingClientRect()
        return { x: b.left + 1, y: b.top + b.height / 2 }
      }
      return null
    })
    expect(await drag(v, 'dragover', at!, [picture])).toEqual({ prevented: true, effect: 'copy' })
    await drag(v, 'drop', at!, [picture])
    await v.page.waitForTimeout(600)
    const saved = await docxBlocks((await v.save()).bytes)
    const pictures = (blocks: typeof saved) => blocks.map((b) => (b.t === 'p' ? b.runs.filter((r) => r.t === 'img').length : 0))
    const i = saved.findIndex((b) => b.t === 'p' && b.runs.some((r) => r.t === 'text' && r.text.includes('Highlights')))
    expect(pictures(saved)[i]).toBe(pictures(before)[i] + 1)
    // right before the word it was dropped on
    const runs = saved[i].t === 'p' ? saved[i].runs : []
    const next = runs[runs.findIndex((r) => r.t === 'img') + 1]
    expect(next.t === 'text' && next.text.startsWith('Highlights')).toBe(true)
  })

  test('in a shadow root (<office-viewer>) the same: the page stays, a picture lands where it was dropped', async () => {
    const v = await viewer({}, { page: 'embed.html' })
    const wc = v.page.locator('#wc')
    await wc.locator('.de-page-inner').first().waitFor()
    await wc.locator('.de-bar button.de-mode', { hasText: 'Edit' }).click()
    await wc.locator('[contenteditable=true]').first().waitFor()
    const at = await centre(v, '#wc .de-pages')
    const images = await wc.locator('.de-pages img').count()
    expect(await drag(v, 'dragover', at, [picture])).toEqual({ prevented: true, effect: 'copy' })
    expect((await drag(v, 'drop', at, [picture])).prevented).toBe(true)
    await v.page.waitForFunction((n) => document.getElementById('wc')!.shadowRoot!.querySelectorAll('.de-pages img').length > n, images)
    expect(v.errors).toEqual([])
  })

  test('a picture dropped on a slide is a new picture at that place; several are all inserted', async () => {
    const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
    const frame = (await v.page.locator('[data-slide="1"]').boundingBox())!
    const at = { x: frame.x + frame.width / 4, y: frame.y + frame.height / 4 }
    const pictures = async (bytes: Buffer) => {
      const { engine, info } = await openFile(bytes)
      const m: any = await engine.call('pptx.slide', [0])
      return { size: info.pptx!, els: m.els.filter((e: any) => e.t === 'pic').map((e: any) => e.box) }
    }
    const before = await pictures(readFileSync(`${SAMPLES}/sample.pptx`))
    await drag(v, 'drop', at, [picture, { ...picture, name: 'two.png' }])
    await v.page.waitForTimeout(800)
    const after = await pictures((await v.save()).bytes)
    expect(after.els.length).toBe(before.els.length + 2)
    const one = after.els[after.els.length - 2]
    expect(Math.abs(one.x + one.w / 2 - after.size.w / 4)).toBeLessThan(3)
    expect(Math.abs(one.y + one.h / 2 - after.size.h / 4)).toBeLessThan(3)
  })

  test('a picture dropped on a workbook is refused in words, not opened', async () => {
    const v = await sheet()
    const at = await centre(v, '.de-grid')
    expect((await drag(v, 'dragover', at, [picture])).prevented).toBe(true)
    await drag(v, 'drop', at, [picture])
    expect(await v.toast()).toContain('cannot be inserted')
    expect((await state(v)).dirty).toBe(false)
    expect(await loads(v)).toBe(1)
  })

  test('another file is opened; with unsaved changes it is asked about first', async () => {
    const v = await sheet()
    const at = await centre(v, '.de-grid')
    await typed(v)
    await drag(v, 'drop', at, [workbook()])
    await v.page.locator('.de-dialog').waitFor()
    await v.page.locator('.de-dialog button', { hasText: 'Cancel' }).click()
    expect(await v.shown('A1')).toBe('UNSAVED')
    expect(await loads(v)).toBe(1)
    await drag(v, 'drop', at, [workbook()])
    await v.page.locator('.de-dialog .de-btn-primary').click()
    await v.waitEvent('load', 2)
    expect(await v.title()).toBe('other.xlsx')
  })

  test('a cell still being typed is asked about too', async () => {
    const v = await sheet()
    const at = await centre(v, '.de-grid')
    await v.clickCell('A1')
    await v.page.keyboard.type('half')
    await drag(v, 'drop', at, [workbook()])
    await v.page.locator('.de-dialog').waitFor()
    expect(await loads(v)).toBe(1)
  })

  test('of several files the first is opened, and that is said', async () => {
    const v = await sheet()
    await drag(v, 'drop', await centre(v, '.de-grid'), [workbook('one.xlsx'), workbook('two.xlsx')])
    expect(await v.toast()).toContain('one.xlsx')
    await v.waitEvent('load', 2)
    expect(await v.title()).toBe('one.xlsx')
  })
})

describe('leaving the page', () => {
  test('asked about only while there are unsaved changes that can be saved', async () => {
    const v = await sheet({ onSave: true }, countLeaving)
    // (the dev server's client listens too)
    const others = await listening(v)
    expect(await asksToStay(v)).toBe(false)
    await typed(v)
    expect(await listening(v)).toBe(others + 1)
    expect(await asksToStay(v)).toBe(true)
    await setProps(v, { warnBeforeLeaving: false })
    await v.page.waitForTimeout(100)
    expect(await listening(v)).toBe(others)
    await setProps(v, { warnBeforeLeaving: true, allowSave: false })
    await v.page.waitForTimeout(100)
    expect(await listening(v)).toBe(others)
    await setProps(v, { allowSave: true })
    await v.save()
    await until(v, '!s.dirty')
    await v.page.waitForTimeout(100)
    expect(await listening(v)).toBe(others)
  })

  test('a cell being typed counts, and no longer once given up', async () => {
    const v = await sheet({}, countLeaving)
    const others = await listening(v)
    await v.clickCell('A1')
    await v.page.keyboard.type('half')
    await v.page.waitForTimeout(100)
    expect(await asksToStay(v)).toBe(true)
    await v.page.keyboard.press('Escape')
    await v.page.waitForTimeout(100)
    expect(await asksToStay(v)).toBe(false)
    expect(await listening(v)).toBe(others)
  })

  test('<office-viewer> warns, and warn-before-leaving="false" turns that off', async () => {
    const v = await viewer({}, { wait: false, page: 'embed.html' })
    const page = v.page
    const edit = async (attr: string) => {
      await page.evaluate((attr) => {
        document.body.innerHTML = `<office-viewer src="samples/sample.xlsx" editable ${attr} style="height:600px"></office-viewer>`
      }, attr)
      await page.locator('office-viewer .de-grid').waitFor()
      await page.waitForTimeout(500)
      await page.locator('office-viewer .de-grid').click({ position: { x: 100, y: 40 } })
      await page.keyboard.type('x')
      await page.keyboard.press('Enter')
      await page.waitForTimeout(500)
      return asksToStay(v)
    }
    await page.waitForFunction(() => !!customElements.get('office-viewer'))
    expect(await edit('warn-before-leaving="false"')).toBe(false)
    expect(await edit('')).toBe(true)
  })
})

describe('controller.save() (#426)', () => {
  test('rejects when onSave does, and the document stays unsaved', async () => {
    const v = await sheet()
    await heldSave(v)
    await typed(v)
    await callSave(v)
    await saves(v, 1)
    expect(await said(v, 1)).toEqual(['waiting'])
    await letSave(v, 0, 'disk full')
    expect(await said(v)).toEqual(['disk full'])
    expect((await state(v)).dirty).toBe(true)
    expect((await v.waitEvent('error')).message).toBe('disk full')
    expect(await v.toast()).toContain('disk full')
  })

  test('a call while a save runs waits for it, and saves once more only for what was edited since', async () => {
    const v = await sheet()
    await heldSave(v)
    await typed(v)
    await callSave(v)
    await saves(v, 1)
    await callSave(v)
    expect(await said(v, 2)).toEqual(['waiting', 'waiting'])
    await letSave(v, 0)
    expect(await said(v)).toEqual(['stored', 'stored'])
    expect(await v.page.evaluate(() => window.__saves.length)).toBe(1)

    await typed(v, 'A2', 'two')
    await callSave(v)
    await saves(v, 2)
    await v.typeCell('A3', 'three')
    await callSave(v)
    await callSave(v)
    await letSave(v, 1)
    await saves(v, 3)
    expect(await said(v, 2)).toEqual(['stored', 'stored', 'stored', 'waiting', 'waiting'])
    await letSave(v, 2)
    expect(await said(v)).toEqual(['stored', 'stored', 'stored', 'stored', 'stored'])
    expect(await v.page.evaluate(() => window.__saves.length)).toBe(3)
    await until(v, '!s.dirty')
  })

  test('not allowed: rejects for unsaved work, resolves with none', async () => {
    const v = await sheet()
    await heldSave(v)
    await setProps(v, { allowSave: false })
    await callSave(v)
    expect(await said(v)).toEqual(['stored'])
    await typed(v)
    await callSave(v)
    expect((await said(v))[1]).toContain('not allowed')
  })

  test('the document replaced meanwhile: what was handed to onSave settles as it goes', async () => {
    const v = await sheet()
    await heldSave(v)
    await typed(v)
    await callSave(v)
    await saves(v, 1)
    await callSave(v)
    await setProps(v, { src: 'samples/sample.docx' })
    await v.waitEvent('load', 2)
    await letSave(v, 0)
    expect(await said(v)).toEqual(['stored', 'stored'])
  })

  test('the document replaced before it was read: rejects, nothing handed over', async () => {
    const v = await sheet({}, undefined)
    // the worker takes its time to build the file
    await v.page.evaluate(() =>
      window.__setProps({
        src: 'samples/sample.csv',
        onLoad: (client) => {
          const call = client.call.bind(client)
          client.call = async (method, ...args) => {
            if (method === 'save') await new Promise((ok) => setTimeout(ok, 1500))
            return call(method, ...args)
          }
        },
      }),
    )
    await v.page.locator('.de-grid').waitFor()
    await until(v, 's.editing')
    await heldSave(v)
    await typed(v)
    await callSave(v)
    await v.page.waitForTimeout(200)
    await setProps(v, { src: 'samples/sample.docx' })
    await v.page.waitForTimeout(2000)
    expect((await said(v))[0]).toContain('closed')
    expect(await v.page.evaluate(() => window.__saves.length)).toBe(0)
  })

  test('a refused save by button or key is no unhandled rejection', async () => {
    const v = await sheet()
    await heldSave(v)
    await typed(v)
    await v.page.keyboard.press('ControlOrMeta+s')
    await saves(v, 1)
    await letSave(v, 0, 'no')
    await v.page.waitForTimeout(200)
    await v.barButton('Save').click()
    await saves(v, 2)
    await letSave(v, 1, 'no')
    await v.page.waitForTimeout(200)
    await v.menu('Save')
    await saves(v, 3)
    await letSave(v, 2, 'no')
    await v.page.waitForTimeout(200)
    expect(v.errors.filter((e) => !e.includes('save failed'))).toEqual([])
  })

  test('a Markdown source saved while its preview is built again is saved, and not said unsaved after', async () => {
    const v = await viewer({ src: 'samples/sample.md', editable: true, controller: true })
    await heldSave(v)
    await v.page.locator('[data-testid=de-code-toggle]').click()
    const source = v.page.locator('.de-src textarea')
    await source.fill('# New\n')
    await callSave(v)
    await saves(v, 1)
    // the preview is another document meanwhile
    await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.trim() === 'New')
    await letSave(v, 0)
    expect(await said(v)).toEqual(['stored'])
    await v.page.waitForTimeout(300)
    expect((await state(v)).dirty).toBe(false)
    // saved before the preview was built: still not unsaved once it is there
    await source.fill('# Two\n')
    await callSave(v)
    await saves(v, 2)
    await letSave(v, 1)
    await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.trim() === 'Two')
    await v.page.waitForTimeout(300)
    expect((await state(v)).dirty).toBe(false)
  })
})

describe('read-only while a menu or a dialog that edits is open (#426)', () => {
  const readOnly = async (v: Viewer) => {
    await setProps(v, { editable: false })
    await v.page.waitForTimeout(300)
  }

  test('the context menu of a sheet and of a sheet tab close', async () => {
    const v = await sheet()
    const p = await v.cellPoint('A3')
    await v.page.mouse.click(p.x, p.y, { button: 'right' })
    await v.page.locator('.de-ctx').waitFor()
    await readOnly(v)
    expect(await v.page.locator('.de-ctx').count()).toBe(0)
    await setProps(v, { editable: true })
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('.de-ctx').count()).toBe(0)
    await v.page.locator('.de-tab[role=tab]').first().click({ button: 'right' })
    await v.page.locator('.de-ctx').waitFor()
    await readOnly(v)
    expect(await v.page.locator('.de-ctx').count()).toBe(0)
  })

  test('the data validation dialog and the question to delete a sheet close', async () => {
    const v = await sheet()
    const p = await v.cellPoint('A3')
    await v.page.mouse.click(p.x, p.y, { button: 'right' })
    await v.page.locator('.de-ctx button', { hasText: 'Data validation' }).click()
    await v.page.locator('.de-dialog').waitFor()
    await readOnly(v)
    expect(await v.page.locator('.de-dialog').count()).toBe(0)
    await setProps(v, { editable: true })
    await v.page.locator('.de-tab[role=tab]').first().click({ button: 'right' })
    await v.page.locator('.de-ctx button', { hasText: 'Delete' }).click()
    await v.page.locator('.de-dialog').waitFor()
    await readOnly(v)
    expect(await v.page.locator('.de-dialog').count()).toBe(0)
  })

  test('a document’s context menu and link dialog close', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true })
    await v.selectText('Quarterly Report')
    await v.page.keyboard.press('ControlOrMeta+k')
    await v.page.locator('.de-dialog').waitFor()
    await readOnly(v)
    expect(await v.page.locator('.de-dialog').count()).toBe(0)
    await setProps(v, { editable: true })
    await v.page.locator('.de-pages p, .de-pages [data-pa]').first().click({ button: 'right' })
    await v.page.locator('.de-ctx').waitFor()
    await readOnly(v)
    expect(await v.page.locator('.de-ctx').count()).toBe(0)
  })

  test('a slide’s context menu closes', async () => {
    const v = await viewer({ src: 'samples/sample.pptx', editable: true })
    await v.page.locator('[data-slide="1"]').click({ button: 'right', position: { x: 10, y: 10 } })
    await v.page.locator('.de-ctx').waitFor()
    await readOnly(v)
    expect(await v.page.locator('.de-ctx').count()).toBe(0)
  })

  test('a comment’s menu and its question to delete close', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, cmOpen: true })
    await v.selectText('Quarterly Report')
    await v.page.locator('.de-cm-new').click()
    await v.page.locator('.de-cm-panel textarea').fill('note')
    await v.page.locator('.de-cm-panel button', { hasText: /^Comment$/ }).click()
    await v.page.locator('.de-cm-panel [aria-haspopup=menu]').first().click()
    await v.page.locator('.de-ctx').waitFor()
    await readOnly(v)
    expect(await v.page.locator('.de-ctx').count()).toBe(0)
  })
})

describe('the password question of a PDF file (#426)', () => {
  test('leaves the focus in a field of the host page', async () => {
    const v = await viewer({ src: 'samples/sample.docx' })
    await v.page.evaluate(() => {
      const host = document.createElement('input')
      host.id = 'host'
      document.body.prepend(host)
      host.focus()
      // pdf.js, as far as asking for the password
      const getDocument = () => {
        const task = { onPassword: (_: unknown, __: number) => {}, destroy: async () => {}, promise: new Promise(() => {}) }
        setTimeout(() => task.onPassword(() => {}, 1), 100)
        return task
      }
      const PDFDataRangeTransport = class { onDataRange() {} }
      window.__setProps({ pdfjs: { getDocument, PDFDataRangeTransport, TextLayer: class {}, version: '4.0.0', GlobalWorkerOptions: { workerSrc: 'x' }, PasswordResponses: { INCORRECT_PASSWORD: 2 } } as never, src: 'samples/sample.pdf' })
    })
    await v.page.locator('.de-dialog').waitFor()
    await v.page.waitForTimeout(200)
    expect(await v.page.evaluate(() => document.activeElement?.id)).toBe('host')
  })
})

/**
 * Something throws as the viewer is drawn (#1168): it is said in the view's own place and to the host, whose page stays,
 * and what was edited is still in the document. The fault is a host's icon that throws, by its name.
 */
import { afterAll, beforeAll, describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { docxParas, paraText, SAMPLES, useBrowser, viewer, xlsxSheet, type Viewer } from './harness'

useBrowser()

/** the host's icons fail for these names from now on */
const failing = (v: Viewer, ...names: string[]) =>
  v.page.evaluate((names) => {
    const w = window as unknown as { __setProps: (p: object) => void }
    w.__setProps({
      icons: (name: string) => {
        if (names.includes(name)) throw new Error(`no icon ${name}`)
      },
    })
  }, names)
const fault = (v: Viewer) => v.page.getByTestId('de-fault')
const again = (v: Viewer) => fault(v).getByRole('button', { name: 'Show again' })
const download = (v: Viewer) => v.download(() => fault(v).getByRole('button', { name: 'Download' }).click())
const told = async (v: Viewer) => (await v.events('error')).map((e) => e.message)
/** (React names each fault that a boundary caught in the console) */
const others = (v: Viewer) => v.errors.filter((e) => !/no icon/.test(e))

/** types in front of the document's first word */
async function type(v: Viewer, text: string) {
  await v.page.locator('.de-ebar').first().waitFor()
  await v.selectText(await v.page.evaluate(() => [...document.querySelectorAll('.de-pages [data-pa] [data-o]')].map((x) => /\w{4,}/.exec(x.textContent!)?.[0]).find((x) => x)!), 'start')
  await v.page.keyboard.type(text)
  await v.page.waitForFunction((t) => document.querySelector('.de-pages')?.textContent?.includes(t), text)
}

describe('a view that cannot be drawn', () => {
  test('document: said in its place, the edits downloaded, shown again with them and with their Undo', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true })
    const first = v.page.locator('.de-page-body [data-pa] [data-o]').first()
    const original = await first.innerText()
    await type(v, 'Kept ')
    await failing(v, 'bold')
    await fault(v).waitFor()
    expect(await fault(v).innerText()).toContain('This document cannot be shown.')
    expect(await fault(v).innerText()).toContain('no icon bold')
    expect(await fault(v).innerText()).toContain('Your changes are still in it')
    expect(await told(v)).toEqual(['no icon bold'])
    // (the rest of the viewer is there)
    expect(await v.title()).toBe('sample.docx')
    expect((await docxParas((await download(v)).bytes)).some((p) => paraText(p).includes('Kept '))).toBe(true)

    // while it goes on failing it is said again, and nothing else happens
    await again(v).click()
    await v.waitEvent('error', 2)
    await fault(v).waitFor()

    await failing(v)
    await again(v).click()
    await first.waitFor()
    expect(await v.pagesText()).toContain('Kept ')
    await v.btn('Undo').click()
    await v.page.waitForFunction(() => !document.querySelector('.de-pages')?.textContent?.includes('Kept '))
    expect(await first.innerText()).toBe(original)
    expect(await fault(v).count()).toBe(0)
    expect(others(v)).toEqual([])
  })

  test('sheet and slides', async () => {
    const x = await viewer({ src: 'samples/sample.xlsx', editable: true })
    await x.typeCell('B2', 'kept')
    await failing(x, 'bold')
    expect((await xlsxSheet((await download(x)).bytes)).cell('B2')).toBe('kept')
    await failing(x)
    await again(x).click()
    await x.page.locator('.de-grid').waitFor()
    await x.waitShown('B2', 'kept')
    expect(others(x)).toEqual([])

    const p = await viewer({ src: 'samples/sample.pptx', editable: true })
    const slides = await p.page.locator('.de-thumb').count()
    await p.page.locator('.de-thumb').first().click()
    await p.page.keyboard.press('ControlOrMeta+d')
    await p.page.waitForFunction((n) => document.querySelectorAll('.de-thumb').length === n, slides + 1)
    await failing(p, 'zoomIn')
    await fault(p).waitFor()
    await failing(p)
    await again(p).click()
    await p.page.waitForFunction((n) => document.querySelectorAll('.de-thumb').length === n, slides + 1)
    expect(others(p)).toEqual([])
  })

  test('another mode or another file is drawn without being asked for', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true })
    await failing(v, 'bold')
    await fault(v).waitFor()
    // (the toolbar is there while editing only)
    await v.barButton('View').click()
    await v.page.locator('.de-page-inner').first().waitFor()
    await v.barButton('Edit').click()
    await fault(v).waitFor()
    await v.page.evaluate(() => window.__setProps({ src: 'samples/sample.pdf', editable: false }))
    await v.ready('pdf')
    expect(await fault(v).count()).toBe(0)
  })

  test('Markdown: Save does not write the text without the edits', async () => {
    const v = await viewer({ src: 'samples/sample.md', editable: true, onSave: true })
    await type(v, 'Kept')
    await failing(v, 'bold')
    await fault(v).waitFor()
    await v.barButton('Save').click()
    expect(await v.toast()).toContain('This document cannot be shown.')
    expect(await v.events('save')).toEqual([])
    // (as the document it is, the edits are had)
    const file = await download(v)
    expect(file.name).toBe('sample.docx')
    expect((await docxParas(file.bytes)).some((p) => paraText(p).includes('Kept'))).toBe(true)
    await failing(v)
    await again(v).click()
    await v.page.locator('.de-ebar').first().waitFor()
    expect((await v.save()).bytes.toString()).toContain('Kept')
  })

  test('what is read of the file while there is no view is there for the next one, also in strict mode', async () => {
    for (const strict of [false, true]) {
      const v = await viewer(
        { src: 'samples/sample.docx', editable: true, ...(strict ? { strict } : {}) },
        {
          wait: false,
          // (the worker's word that all is read is held until `__rest()`)
          setup: (v) =>
            v.page.addInitScript(() => {
              const set = Object.getOwnPropertyDescriptor(Worker.prototype, 'onmessage')!.set!
              Object.defineProperty(Worker.prototype, 'onmessage', {
                set(on: (e: MessageEvent) => void) {
                  set.call(this, (e: MessageEvent) => {
                    if (e.data?.event === 'docx:done') (window as any).__rest = () => on(e)
                    else on(e)
                  })
                },
              })
            }),
        },
      )
      // (the first pages are laid out, not only begun)
      await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('Merged footer cell'))
      const text = await v.pagesText()
      await failing(v, 'zoomIn')
      await fault(v).waitFor()
      await v.page.waitForFunction(() => (window as any).__rest)
      await v.page.evaluate(() => (window as any).__rest())
      await failing(v)
      await again(v).click()
      // (it is edited only once it is read to its end)
      await type(v, 'Whole ')
      expect((await v.pagesText()).replace('Whole ', '')).toBe(text)
    }
  })

  test('what an input method was composing is no more: what is typed once the view is back is in the file', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    await type(v, 'Kept ')
    await (await v.ctx.newCDPSession(v.page)).send('Input.imeSetComposition', { text: 'ni', selectionStart: 2, selectionEnd: 2 })
    await failing(v, 'bold')
    await fault(v).waitFor()
    await failing(v)
    await again(v).click()
    await v.page.locator('.de-page-inner').first().waitFor()
    await type(v, 'Typed ')
    const paras = (await docxParas((await v.save()).bytes)).map(paraText)
    for (const text of ['Kept ', 'Typed ']) expect(paras.some((p) => p.includes(text))).toBe(true)
  })

  test('the keyboard is not left to the page: Ctrl+S saves', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    await type(v, 'Kept ')
    await failing(v, 'bold')
    await fault(v).waitFor()
    await v.page.keyboard.press('ControlOrMeta+s')
    await v.waitEvent('save')
    // (a view that fails while the reader is elsewhere takes no focus)
    await failing(v)
    await again(v).click()
    await v.page.locator('.de-page-inner').first().waitFor()
    await v.page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur())
    await failing(v, 'bold')
    await fault(v).waitFor()
    expect(await v.page.evaluate(() => document.activeElement === document.body)).toBe(true)
  })

  test('no download is offered where the host allows none', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, allowDownload: false })
    await failing(v, 'bold')
    await again(v).waitFor()
    expect(await fault(v).getByRole('button').count()).toBe(1)
  })
})

/** what each `DocxView` on the page shows: how high its pages are together (only those near the view are drawn), the text of the first */
const views = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll('.de-pages')].map((p) => ({ height: p.clientHeight, text: p.querySelector('.de-page-inner')?.textContent })))

test('DocxView on its own: each of two of one client shows the whole document, and so does the next one', async () => {
  for (const strict of [false, true]) {
    const v = await viewer({ file: 'samples/sample.docx', views: 2, ...(strict ? { strict } : {}) }, { page: 'view.html' })
    const all = (n: number) => v.page.waitForFunction((n) => {
      const pages = [...document.querySelectorAll('.de-pages')]
      return pages.length === n && pages[0].clientHeight > 2000 && pages.every((p) => p.clientHeight === pages[0].clientHeight && (p.querySelector('.de-page-inner')?.textContent ?? '').length > 100)
    }, n)
    const set = (n: number) => v.page.evaluate((n) => (window as unknown as { __views: (n: number) => void }).__views(n), n)
    await all(2)
    const [one, two] = await views(v)
    expect(two).toEqual(one)
    // one more, once the file is read; none; one again
    await set(3)
    await all(3)
    await set(0)
    await set(1)
    await all(1)
    expect(await views(v)).toEqual([one])
    expect(v.errors).toEqual([])
  }
})

test('DocxView hidden while something beside it is waited for is as it was after that', async () => {
  const v = await viewer({ file: 'samples/sample.docx', views: 2 }, { page: 'view.html' })
  const wait = (on: boolean) => v.page.evaluate((on) => (window as unknown as { __wait: (on: boolean) => void }).__wait(on), on)
  const look = () => v.page.evaluate(() => [...document.querySelectorAll('.de-scroll')].map((s) => [s.scrollTop, Math.round(s.querySelector('.de-page')!.getBoundingClientRect().width)]))
  await v.page.waitForFunction(() => [...document.querySelectorAll('.de-pages')].every((p) => p.clientHeight > 2000 && p.querySelector('.de-page-inner')))
  for (const i of [0, 1]) for (let n = 0; n < 2; n++) await v.page.getByRole('button', { name: 'Zoom in' }).nth(i).click()
  await v.page.waitForTimeout(300)
  await v.page.evaluate(() => document.querySelectorAll('.de-scroll').forEach((s, i) => (s.scrollTop = 900 + i * 100)))
  await v.page.waitForTimeout(300)
  const was = await look()
  expect(was.map(([y]) => y)).toEqual([900, 1000])
  await wait(true)
  await v.page.locator('#waiting').waitFor({ state: 'attached' })
  await wait(false)
  await v.page.locator('.de-scroll').first().waitFor()
  await v.page.waitForTimeout(300)
  expect(await look()).toEqual(was)
  expect(v.errors).toEqual([])
})

describe('the other parts', () => {
  test('the bar, the comments and a dialog: the document stays, with its edits', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, me: 'Ann' })
    await type(v, 'Kept ')
    await failing(v, 'comment', 'view')
    await v.waitEvent('error')
    // (its buttons are gone, not the document)
    await v.page.waitForFunction(() => !document.querySelector('.de-cm-toggle'))
    expect(await v.pagesText()).toContain('Kept ')
    expect(await v.page.locator('.de-page-inner').count()).toBeGreaterThan(0)

    // a dialog is closed, and says why
    await failing(v)
    await v.page.evaluate(() => {
      const w = window as unknown as { __setProps: (p: object) => void }
      w.__setProps({
        components: {
          Dialog: () => {
            throw new Error('no dialog')
          },
        },
      })
    })
    await v.menu('Rename…')
    expect(await v.toast()).toBe('no dialog')
    expect(await told(v)).toContain('no dialog')
    expect(await v.pagesText()).toContain('Kept ')
  })

  test('the whole viewer: said in its place, with a way to open it again; the page around it stays', async () => {
    const v = await viewer({ src: 'samples/sample.docx' })
    await v.page.evaluate(() => {
      const w = window as unknown as { __setProps: (p: object) => void }
      w.__setProps({
        fileMenuItems: {
          map() {
            throw new Error('no items')
          },
        },
      })
    })
    await fault(v).waitFor()
    expect(await told(v)).toEqual(['no items'])
    expect(await v.page.locator('.de-root').count()).toBe(1)
    await v.page.evaluate(() => window.__setProps({ fileMenuItems: undefined }))
    await again(v).click()
    await v.page.locator('.de-page-inner').first().waitFor()
  })

  test('<office-viewer>: an `error` event, and the element is not empty', async () => {
    const v = await viewer({}, { page: 'embed.html' })
    await v.page.locator('#wc .de-page-inner').first().waitFor()
    const heard = v.page.evaluate(
      () =>
        new Promise<string>((done) => {
          const el = document.getElementById('wc') as HTMLElement & { icons: unknown }
          el.addEventListener('error', (e) => done((e as unknown as CustomEvent<Error>).detail.message))
          el.icons = (name: string) => {
            if (name === 'zoomIn') throw new Error(`no icon ${name}`)
          }
        }),
    )
    expect(await heard).toBe('no icon zoomIn')
    await v.page.locator('#wc').getByTestId('de-fault').waitFor()
  })
})

describe('in a room', () => {
  const PORT = 21_000 + Math.floor(Math.random() * 1000)
  const HTTP = `http://localhost:${PORT}`
  let server: ReturnType<typeof Bun.spawn> | null = null
  beforeAll(async () => {
    server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
    for (let i = 0; i < 100; i++) {
      try {
        if ((await fetch(HTTP)).ok) return
      } catch {
        // not listening yet
      }
      await Bun.sleep(50)
    }
    throw new Error('collab server did not start')
  })
  afterAll(() => server?.kill())

  test('what the others write while one has no view is there when it is shown again, and both go on', async () => {
    await fetch(`${HTTP}/rooms/fault/file`, { method: 'PUT', body: readFileSync(`${SAMPLES}/sample.docx`), headers: { 'X-File-Name': 'sample.docx' } })
    const join = (user: string) => viewer({ src: `${HTTP}/rooms/fault/file?seq=0`, name: 'sample.docx', collab: `ws://localhost:${PORT}/collab`, room: 'fault', user, editable: true })
    const [a, b] = [await join('Ann'), await join('Bob')]
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    const shows = (v: Viewer, text: string) => v.page.waitForFunction((t) => document.querySelector('.de-pages')?.textContent?.includes(t), text, { timeout: 20_000 })
    await type(a, 'Ann ')
    await shows(b, 'Ann ')
    await failing(a, 'bold')
    await fault(a).waitFor()
    await type(b, 'Bob ')
    // (what she downloads has it as soon as it came)
    for (let n = 0; n < 20; n++) if ((await docxParas((await download(a)).bytes)).some((p) => paraText(p).includes('Bob '))) break
    await failing(a)
    await again(a).click()
    await shows(a, 'Bob ')
    expect(await a.pagesText()).toBe(await b.pagesText())
    await type(a, 'Again ')
    await shows(b, 'Again ')
    expect(await a.pagesText()).toBe(await b.pagesText())
  })
})

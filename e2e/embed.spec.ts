import { describe, expect, test } from 'bun:test'
import { parasToDocx } from '../src/core/convert'
import { bareDocx } from '../test/docx-builder'
import { testFont } from '../test/font-builder'
import { linesPdf } from '../test/pdf-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

describe('embedding without React', () => {
  test('<office-viewer>: shadow DOM, attributes, load event', async () => {
    const v = await viewer({}, { page: 'embed.html' })
    const wc = v.page.locator('#wc')
    await wc.locator('.de-page-inner').first().waitFor()
    // rendered inside the element's shadow root, styles included there
    expect(await v.page.evaluate(() => !!document.getElementById('wc')!.shadowRoot?.querySelector('style#office-engine-styles'))).toBe(true)
    expect(await v.page.evaluate(() => (window as any).__wcEvents)).toEqual([{ kind: 'docx', name: 'sample.docx' }])
    // save="false" file-menu="false"
    expect(await wc.locator('.de-file').count()).toBe(0)
    await wc.locator('.de-bar button.de-mode', { hasText: 'Edit' }).click()
    expect(await wc.locator('.de-bar button.de-mode', { hasText: /^(Save|Download)$/ }).count()).toBe(0)
    // attributes are live
    await v.page.evaluate(() => document.getElementById('wc')!.setAttribute('toolbar', 'false'))
    await wc.locator('.de-bar').waitFor({ state: 'detached' })
    await v.page.evaluate(() => document.getElementById('wc')!.setAttribute('src', 'samples/sample.pptx'))
    await wc.locator('.de-slide-inner').first().waitFor()
    await v.page.evaluate(() => document.getElementById('wc')!.setAttribute('theme', 'dark'))
    await wc.locator('.de-root.de-dark').waitFor()
    // N3-010: one `load` per document (an attribute change is not a load)
    await v.page.waitForTimeout(300)
    expect(await v.page.evaluate(() => (window as any).__wcEvents)).toEqual([
      { kind: 'docx', name: 'sample.docx' },
      { kind: 'pptx', name: 'sample.pptx' },
    ])
    expect(v.errors).toEqual([])
  })

  test('<office-viewer>: file property', async () => {
    const v = await viewer({}, { page: 'embed.html' })
    await v.page.evaluate(async () => {
      const wc = document.getElementById('wc') as HTMLElement & { file?: Blob }
      wc.file = await (await fetch('samples/sample.xlsx')).blob()
    })
    await v.page.locator('#wc .de-grid').waitFor()
  })

  test('<office-viewer>: file set before the element is defined (#427)', async () => {
    // the property lands on the element as the parser makes it, before the module that defines it runs
    const v = await viewer(
      {},
      {
        page: 'embed.html',
        setup: (v) =>
          v.ctx.addInitScript(() => {
            const seen = new MutationObserver(() => {
              const el = document.getElementById('wc') as (HTMLElement & { file?: Blob }) | null
              if (!el) return
              seen.disconnect()
              el.setAttribute('name', 'late.csv')
              el.file = new Blob(['late,value'])
            })
            seen.observe(document, { childList: true, subtree: true })
          }),
      },
    )
    await v.page.locator('#wc .de-grid').waitFor()
    expect(await v.page.evaluate(() => (window as any).__wcEvents)).toEqual([{ kind: 'xlsx', name: 'late.csv' }])
    // and the accessor works from then on
    await v.page.evaluate(async () => {
      const el = document.getElementById('wc') as HTMLElement & { file?: Blob }
      el.setAttribute('name', 'sample.docx')
      el.file = await (await fetch('samples/sample.docx')).blob()
    })
    await v.page.locator('#wc .de-page-inner').first().waitFor()
    expect(v.errors).toEqual([])
  })

  test('<office-viewer>: moving the element keeps the document, its edits and the scroll position (#427)', async () => {
    const paras = Array.from({ length: 300 }, (_, i) => ({ runs: [{ text: `Paragraph ${i + 1}` }] }))
    const docx = Buffer.from(await (await parasToDocx(paras)).arrayBuffer())
    const v = await viewer({}, { page: 'embed.html', setup: (v) => v.ctx.route('**/gen/long.docx', (r) => r.fulfill({ body: docx })) })
    const wc = v.page.locator('#wc')
    await wc.locator('.de-page-inner').first().waitFor()
    await v.page.evaluate(() => document.getElementById('wc')!.setAttribute('src', 'gen/long.docx'))
    await wc.getByText('Paragraph 1', { exact: true }).waitFor()
    await wc.locator('.de-bar button.de-mode', { hasText: 'Edit' }).click()
    await wc.getByText('Paragraph 2', { exact: true }).click()
    await v.page.keyboard.press('End')
    await v.page.keyboard.type(' typed')
    await wc.getByText('Paragraph 2 typed', { exact: true }).waitFor()
    const scroller = wc.locator('.de-scroll')
    const top = () => scroller.evaluate((el) => el.scrollTop)
    await scroller.evaluate((el) => (el.scrollTop = 4000))
    await v.page.waitForTimeout(300)
    expect(await top()).toBe(4000)
    const loads = () => v.page.evaluate(() => (window as any).__wcEvents.length)
    const before = await loads()

    await v.page.evaluate(() => {
      const box = document.createElement('div')
      document.body.prepend(box)
      box.append(document.getElementById('wc')!)
    })
    await v.page.waitForTimeout(300)
    expect(await top()).toBe(4000)
    expect(await loads()).toBe(before)
    await scroller.evaluate((el) => (el.scrollTop = 0))
    await wc.getByText('Paragraph 2 typed', { exact: true }).waitFor()

    // an element taken out for good is torn down
    const left = await v.page.evaluate(async () => {
      const el = document.getElementById('wc')!
      el.remove()
      await new Promise((r) => setTimeout(r))
      return el.shadowRoot!.childNodes.length
    })
    expect(left).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('<office-viewer>: moved into another document, the viewer is mounted again there (#427)', async () => {
    const v = await viewer({}, { page: 'embed.html' })
    await v.page.locator('#wc .de-page-inner').first().waitFor()
    await v.page.evaluate(() => {
      const frame = document.createElement('iframe')
      frame.style.cssText = 'width:100%;height:500px'
      document.body.prepend(frame)
      frame.contentDocument!.body.append(document.getElementById('wc')!)
    })
    await v.page.frameLocator('iframe').locator('#wc .de-page-inner').first().waitFor()
    await v.page.waitForFunction(() => (window as any).__wcEvents.length === 2)
    expect(v.errors).toEqual([])
  })

  test('<office-viewer>: fonts attribute (URLs), fonts property (bytes too)', async () => {
    const font = Buffer.from(testFont({ family: 'Wide Test' }))
    const docx = Buffer.from(await (await parasToDocx([{ runs: [{ text: 'Wide', set: { font: 'Wide Test' } }] }])).arrayBuffer())
    const asked: string[] = []
    const v = await viewer(
      {},
      {
        page: 'embed.html',
        setup: (v) =>
          v.ctx.route('**/gen/**', (r) => {
            const name = new URL(r.request().url()).pathname.split('/').pop()!
            asked.push(name)
            return r.fulfill({ body: name.endsWith('.docx') ? docx : font })
          }),
      },
    )
    const wc = v.page.locator('#wc')
    await wc.locator('.de-page-inner').first().waitFor()
    const faces = () => v.page.evaluate(() => [...document.fonts].map((f) => `${f.family.replace(/"/g, '')} ${f.status}`))
    await v.page.evaluate(() => {
      const el = document.getElementById('wc')!
      el.setAttribute('fonts', JSON.stringify([{ family: 'Wide Test', src: '/gen/wide.ttf' }]))
      el.setAttribute('src', 'gen/wide.docx')
    })
    await v.page.waitForFunction(() => [...document.fonts].some((f) => f.status === 'loaded'))
    expect(asked).toEqual(['wide.docx', 'wide.ttf'])
    expect(await faces()).toEqual(['Wide Test loaded'])
    // the property wins over the attribute: the bytes, and the file at the URL is let go
    await v.page.evaluate((bytes) => {
      const el = document.getElementById('wc') as HTMLElement & { fonts?: unknown }
      el.fonts = [{ family: 'Wide Test', src: new Uint8Array(bytes).buffer, weight: 700 }]
    }, [...font])
    await v.page.waitForFunction(() => [...document.fonts].length === 1 && [...document.fonts][0].weight === '700')
    expect(await faces()).toEqual(['Wide Test loaded'])
    expect(asked).toEqual(['wide.docx', 'wide.ttf'])
    expect(v.errors).toEqual([])
  })

  test('mount(): options, update(), destroy()', async () => {
    const v = await viewer({}, { page: 'embed.html' })
    const host = v.page.locator('#mounted')
    await host.locator('.de-grid').waitFor()
    expect(await host.locator('.de-bar').count()).toBe(0)
    await v.page.evaluate(() => (window as any).__mounted.update({ toolbar: true }))
    await host.locator('.de-bar').waitFor()
    expect(await host.locator('.de-title').innerText()).toBe('sample.xlsx')
    await v.page.evaluate(() => (window as any).__mounted.destroy())
    expect(await host.innerHTML()).toBe('')
  })

  test('locale and strings update live through mount() and the web component', async () => {
    const v = await viewer({}, { page: 'embed.html' })
    const wc = v.page.locator('#wc')
    const host = v.page.locator('#mounted')
    await wc.locator('.de-page-inner').first().waitFor()
    await host.locator('.de-grid').waitFor()
    await v.page.evaluate(() => {
      const el = document.getElementById('wc') as HTMLElement & { strings?: { file?: { menu?: string } } }
      el.setAttribute('file-menu', 'true')
      const de = window.__german
      el.strings = { ...de, file: { ...de.file, menu: 'Ablage' } }
      ;(window as any).__mounted.update({ toolbar: true, strings: { ...de, file: { ...de.file, menu: 'Dateien' } } })
    })
    await wc.getByRole('button', { name: 'Ablage', exact: true }).waitFor()
    await host.getByRole('button', { name: 'Dateien', exact: true }).waitFor()
    await wc.getByRole('button', { name: 'Ablage', exact: true }).click()
    expect(await wc.locator('.de-dd-pop').innerText()).toContain('Öffnen…')
    await v.page.keyboard.press('Escape')
    await v.page.evaluate(() => {
      const el = document.getElementById('wc') as HTMLElement & { strings?: object }
      el.strings = undefined
      el.setAttribute('locale', 'fr-FR')
      ;(window as any).__mounted.update({ locale: 'en', strings: undefined })
    })
    await wc.getByRole('button', { name: 'File', exact: true }).waitFor()
    await host.getByRole('button', { name: 'File', exact: true }).waitFor()
    expect((await v.page.evaluate(() => (window as any).__wcEvents)).length).toBe(1)
    expect(v.errors).toEqual([])
  })

  test('<office-viewer locale>: numbers typed are read in it; the attribute is live (#17)', async () => {
    const v = await viewer({}, { page: 'embed.html' })
    const wc = v.page.locator('#wc')
    await wc.locator('.de-page-inner').first().waitFor()
    await v.page.evaluate(() => {
      const el = document.getElementById('wc')!
      el.setAttribute('locale', 'de-DE')
      el.setAttribute('src', 'samples/sample.xlsx')
    })
    await wc.locator('.de-grid').waitFor()
    await wc.locator('.de-bar button.de-mode', { hasText: 'Edit' }).click()
    const size = wc.locator('input[aria-label="Font size"]')
    const typeSize = async (text: string) => {
      await size.click()
      await size.fill(text)
      await size.press('Enter')
      await v.page.waitForTimeout(300)
    }
    await typeSize('12,5')
    expect(await size.inputValue()).toBe('12,5')
    await v.page.evaluate(() => document.getElementById('wc')!.removeAttribute('locale'))
    await v.page.waitForFunction(() => (document.getElementById('wc')!.shadowRoot!.querySelector('input[aria-label="Font size"]') as HTMLInputElement).value === '12.5')
    await typeSize('1,234')
    expect(await size.inputValue()).toBe('12.5')
    await typeSize('10,5')
    expect(await size.inputValue()).toBe('10.5')
    expect(v.errors).toEqual([])
  })

  /** moves the element into a frame of the page (one in standards mode, as a host's page is: about:blank is not) */
  const intoFrame = (v: Viewer, allow = '') =>
    v.page.evaluate(async (allow) => {
      const frame = document.createElement('iframe')
      frame.allow = allow
      frame.style.cssText = 'width:100%;height:700px;border:0'
      frame.srcdoc = '<!doctype html><body></body>'
      document.body.prepend(frame)
      await new Promise((r) => (frame.onload = r))
      const wc = document.getElementById('wc')!
      wc.style.height = '650px'
      frame.contentDocument!.body.append(wc)
    }, allow)

  /** `<office-viewer>` on a page of its own, showing the sample of `kind`, being edited; `framed`: moved into a frame of the page first */
  async function editing(kind: 'docx' | 'pptx' | 'xlsx', framed: boolean) {
    const v = await viewer({}, { page: 'embed.html' })
    const shown = { docx: '.de-page-inner', pptx: '.de-slide-inner', xlsx: '.de-grid' }[kind]
    await v.page.locator('#wc .de-page-inner').first().waitFor()
    if (kind !== 'docx') await v.page.evaluate((k) => document.getElementById('wc')!.setAttribute('src', `samples/sample.${k}`), kind)
    await v.page.locator(`#wc ${shown}`).first().waitFor()
    if (framed) await intoFrame(v)
    const wc = (framed ? v.page.frameLocator('iframe') : v.page).locator('#wc')
    await wc.locator(shown).first().waitFor()
    await wc.locator('.de-bar button.de-mode', { hasText: 'Edit' }).click()
    await wc.locator('.de-ebar').waitFor()
    await v.page.waitForTimeout(500)
    return { v, wc }
  }
  type Framed = Awaited<ReturnType<typeof editing>>['wc']
  const textBox = async (v: Viewer, wc: Framed) => {
    await wc.locator('.de-slide-frame[data-slide="1"] [data-top]').first().dblclick()
    await wc.locator('.de-txt-edit').waitFor()
    await v.page.waitForTimeout(300)
    await v.page.keyboard.press('End')
  }
  const reads = async (v: Viewer, at: Framed, want: string) => {
    for (const until = Date.now() + 10_000; Date.now() < until && (await at.innerText()) !== want; ) await v.page.waitForTimeout(50)
    expect(await at.innerText()).toBe(want)
  }

  test.each([['text', false], ['text', true], ['formatted text', false]])('<office-viewer>: %s dropped from the page around it goes in the document (in a frame: %p) (#1202)', async (kind, framed) => {
    const { v, wc } = await editing('docx', framed)
    const doc = framed ? v.page.frameLocator('iframe') : v.page
    await v.page.evaluate(
      ([kind, framed]) => {
        const doc = framed ? document.querySelector('iframe')!.contentDocument! : document
        const from = doc.createElement('div')
        from.id = 'from'
        from.draggable = true
        from.textContent = 'drag me'
        from.addEventListener('dragstart', (e) => {
          e.dataTransfer!.setData('text/plain', 'DROPPED')
          if (kind !== 'text') e.dataTransfer!.setData('text/html', '<b>DROPPED</b>')
        })
        doc.body.prepend(from)
      },
      [kind, framed] as const,
    )
    const title = wc.locator('[data-pa="0"]')
    const text = (await wc.locator('[data-pa="1"]').innerText()).trim()
    // (the caret is elsewhere: what is dropped goes to the pointer)
    await wc.locator('[data-pa="1"]').click()
    const words = title.getByText('Quarterly Report')
    const box = (await words.boundingBox())!
    await doc.locator('#from').dragTo(words, { targetPosition: { x: box.width - 1, y: box.height / 2 } })
    await reads(v, title, 'Quarterly ReportDROPPED')
    // what is typed goes on after it, in the page and in the document
    await v.page.keyboard.type('!?')
    await reads(v, title, 'Quarterly ReportDROPPED!?')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.keyboard.press('ControlOrMeta+z')
    await reads(v, title, 'Quarterly Report')
    expect((await wc.locator('[data-pa="1"]').innerText()).trim()).toBe(text)
    expect(v.errors).toEqual([])
  })

  test('<office-viewer> in a frame: text is typed and selected where the caret is (#1160)', async () => {
    const { v, wc } = await editing('docx', true)
    const title = wc.locator('[data-pa="0"]')
    const box = (await title.getByText('Quarterly Report').boundingBox())!
    await title.getByText('Quarterly Report').click({ position: { x: box.width - 1, y: box.height / 2 } })
    await v.page.keyboard.type('END')
    await reads(v, title, 'Quarterly ReportEND')
    // a selection made backwards, then one letter shorter again: the end that moves is its left one
    for (const k of ['Shift+ArrowLeft', 'Shift+ArrowLeft', 'Shift+ArrowLeft', 'Shift+ArrowRight']) await v.page.keyboard.press(k)
    await v.page.waitForTimeout(100)
    await v.page.keyboard.type('nd')
    await reads(v, title, 'Quarterly ReportEnd')
    // the toolbar follows the selection, and a list of it closes on a press in the text
    await v.page.keyboard.press('Shift+Home')
    await v.page.keyboard.press('ControlOrMeta+b')
    await wc.locator('button[aria-label^="Bold"][aria-pressed="true"]').waitFor()
    await wc.locator('button[aria-label^="Text color"]').first().click()
    await wc.locator('.de-tb-pop').waitFor()
    // (past the right end of what the popup covers)
    const line = (await title.boundingBox())!
    await title.click({ position: { x: line.width - 5, y: line.height / 2 } })
    await wc.locator('.de-tb-pop').waitFor({ state: 'detached' })
    await title.click({ button: 'right' })
    await wc.locator('.de-ctx').first().waitFor()
    // (the menu opened in the middle of the line: a press to the left of it)
    await title.click({ position: { x: 5, y: line.height / 2 } })
    await wc.locator('.de-ctx').waitFor({ state: 'detached' })
    expect(v.errors).toEqual([])
  })

  test('<office-viewer> in a frame: a slide is typed in and its shapes are dragged (#1160)', async () => {
    const { v, wc } = await editing('pptx', true)
    const shape = wc.locator('.de-slide-frame[data-slide="1"] [data-top]').first()
    const before = (await shape.boundingBox())!
    await v.page.mouse.move(before.x + 10, before.y + 5)
    await v.page.mouse.down()
    await v.page.mouse.move(before.x + 70, before.y + 45, { steps: 5 })
    await v.page.mouse.up()
    await v.page.waitForTimeout(300)
    expect((await shape.boundingBox())!.x - before.x).toBeGreaterThan(30)
    await textBox(v, wc)
    await v.page.keyboard.type(' END')
    await reads(v, wc.locator('.de-txt-edit'), 'office-engine END')
    expect(v.errors).toEqual([])
  })

  test('<office-viewer> in a frame: cells are selected by dragging, and typed into (#1160)', async () => {
    const { v, wc } = await editing('xlsx', true)
    const grid = (await wc.locator('.de-grid').boundingBox())!
    await v.page.mouse.move(grid.x + 80, grid.y + 40)
    await v.page.mouse.down()
    await v.page.mouse.move(grid.x + 300, grid.y + 100, { steps: 5 })
    await v.page.mouse.up()
    const ref = wc.locator('.de-fx-ref')
    expect(await ref.innerText()).toContain(':')
    const picked = await ref.innerText()
    // the button is up: the pointer moving on selects nothing more
    await v.page.mouse.move(grid.x + 500, grid.y + 200, { steps: 3 })
    expect(await ref.innerText()).toBe(picked)
    await v.page.keyboard.type('typed here')
    await v.page.keyboard.press('Enter')
    await wc.locator('.de-grid').getByText('typed here').first().waitFor()
    expect(v.errors).toEqual([])
  })

  test('<office-viewer> in a frame: the fonts the host declares are those of the frame too (#1160)', async () => {
    const font = Buffer.from(testFont({ family: 'Wide Test' }))
    const docx = Buffer.from(await (await parasToDocx([{ runs: [{ text: 'Wide', set: { font: 'Wide Test' } }] }])).arrayBuffer())
    const v = await viewer({}, { page: 'embed.html', setup: (v) => v.ctx.route('**/gen/**', (r) => r.fulfill({ body: r.request().url().endsWith('.docx') ? docx : font })) })
    await v.page.locator('#wc .de-page-inner').first().waitFor()
    await intoFrame(v)
    await v.page.frameLocator('iframe').locator('#wc .de-page-inner').first().waitFor()
    const there = () =>
      v.page.evaluate(() => [...document.querySelector('iframe')!.contentDocument!.fonts].map((f) => `${f.family.replace(/"/g, '')} ${f.status}`))
    await v.page.evaluate(() => {
      const el = document.querySelector('iframe')!.contentDocument!.getElementById('wc')!
      el.setAttribute('fonts', JSON.stringify([{ family: 'Wide Test', src: '/gen/wide.ttf' }]))
      el.setAttribute('src', 'gen/wide.docx')
    })
    for (const until = Date.now() + 10_000; Date.now() < until && (await there()).join() !== 'Wide Test loaded'; ) await v.page.waitForTimeout(50)
    expect(await there()).toEqual(['Wide Test loaded'])
    // the file is let go: so is its face there
    await v.page.evaluate(() => document.querySelector('iframe')!.contentDocument!.getElementById('wc')!.removeAttribute('fonts'))
    for (const until = Date.now() + 10_000; Date.now() < until && (await there()).length; ) await v.page.waitForTimeout(50)
    expect(await there()).toEqual([])
    expect(v.errors).toEqual([])
  })

  test('<office-viewer> in a frame: a copy of all pages of a PDF takes them all (#1160)', async () => {
    // (more pages than are in the DOM at once)
    const pdf = Buffer.from(linesPdf(12))
    const v = await viewer({}, { page: 'embed.html', setup: (v) => v.ctx.route('**/gen/long.pdf', (r) => r.fulfill({ body: pdf })) })
    await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
    await v.page.locator('#wc .de-page-inner').first().waitFor()
    await intoFrame(v)
    await v.page.evaluate(() => {
      const el = document.querySelector('iframe')!.contentDocument!.getElementById('wc') as HTMLElement & { pdfjs?: unknown }
      el.pdfjs = window.__pdfjs
      el.setAttribute('src', 'gen/long.pdf')
    })
    const wc = v.page.frameLocator('iframe').locator('#wc')
    await wc.locator('.de-pdf-page .textLayer span').first().waitFor()
    await wc.locator('.de-pdf').focus()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.waitForTimeout(500)
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.page.waitForTimeout(1000)
    const copied = await v.page.evaluate(() => navigator.clipboard.readText())
    expect(copied).toBe(Array.from({ length: 12 }, (_, i) => `First line of page ${i + 1}\nLast line of page ${i + 1}`).join('\n\n'))
    expect(v.errors).toEqual([])
  })

  test('<office-viewer> in a frame: the slide show of F5 fits the frame, and follows its size (#1160)', async () => {
    const v = await viewer({}, { page: 'embed.html' })
    await v.page.locator('#wc .de-page-inner').first().waitFor()
    await v.page.evaluate(() => document.getElementById('wc')!.setAttribute('src', 'samples/sample.pptx'))
    await v.page.locator('#wc .de-slide-inner').first().waitFor()
    // (a frame that may not fill the screen: the show is as large as the frame, not as the page around it)
    await intoFrame(v, "fullscreen 'none'")
    const wc = v.page.frameLocator('iframe').locator('#wc')
    await wc.locator('.de-slide-inner').first().click()
    await v.page.keyboard.press('F5')
    const slide = wc.locator('.de-present .de-slide-inner')
    await slide.waitFor()
    /** how much of the frame the slide takes, across and down: all of one of the two, no more of either */
    const taken = async () => {
      const box = (await slide.boundingBox())!
      const frame = (await v.page.locator('iframe').boundingBox())!
      return Math.round(100 * Math.max(box.width / frame.width, box.height / frame.height))
    }
    await v.page.waitForTimeout(300)
    expect(await taken()).toBe(100)
    await v.page.evaluate(() => (document.querySelector('iframe')!.style.height = '400px'))
    await v.page.waitForTimeout(300)
    expect(await taken()).toBe(100)
    await v.page.keyboard.press('Escape')
    await wc.locator('.de-present').waitFor({ state: 'detached' })
    // (the browser says of the frame what it was told: nothing else)
    expect(v.errors.filter((e) => !e.includes('fullscreen is not allowed'))).toEqual([])
  })

  /** a long document in `<office-viewer>` in a frame, edited: a paragraph and then a row cut over a page break */
  async function longFramed(mac: boolean) {
    const p = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`
    const lines = (n: number, of: string) => `<w:p>${Array.from({ length: n }, (_, i) => `<w:r><w:t>${of}${i + 1} and some words</w:t>${i < n - 1 ? '<w:br/>' : ''}</w:r>`).join('')}</w:p>`
    const paras = (n: number, of: string) => Array.from({ length: n }, (_, i) => p(`${of}${i + 1}`)).join('')
    const cell = (c: string) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${c}</w:tc>`
    const table = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="4000"/>'.repeat(2)}</w:tblGrid><w:tr>${cell(lines(20, 'a'))}${cell(lines(30, 'b'))}</w:tr></w:tbl>`
    // every line 12 pt: a letter page holds 54 of them
    const sheet = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>'
    const body = paras(40, 'q') + lines(30, 'z') + paras(24, 'r') + table + p('After') + sheet
    const docx = Buffer.from(await (await bareDocx(body, { pPrDefault: '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>' })).arrayBuffer())
    const v = await viewer(
      {},
      {
        page: 'embed.html',
        setup: async (v) => {
          if (mac) await v.ctx.addInitScript(() => Object.defineProperty(Navigator.prototype, 'platform', { get: () => 'MacIntel' }))
          await v.ctx.route('**/gen/cut.docx', (r) => r.fulfill({ body: docx }))
        },
      },
    )
    await v.page.locator('#wc .de-page-inner').first().waitFor()
    await v.page.evaluate(() => document.getElementById('wc')!.setAttribute('src', 'gen/cut.docx'))
    await v.page.locator('#wc').getByText('q1', { exact: true }).waitFor()
    await intoFrame(v)
    const wc = v.page.frameLocator('iframe').locator('#wc')
    await wc.locator('.de-bar button.de-mode', { hasText: 'Edit' }).click()
    await wc.locator('.de-ebar').waitFor()
    await v.page.waitForTimeout(500)
    const scroller = wc.locator('.de-scroll')
    /** where the view is, where the caret is, and whether it is seen */
    const at = () =>
      scroller.evaluate((el) => {
        const selection = el.ownerDocument.getSelection() as unknown as { getComposedRanges: (o: { shadowRoots: Node[] }) => StaticRange[] }
        const end = selection.getComposedRanges({ shadowRoots: [el.getRootNode()] })[0]
        const range = el.ownerDocument.createRange()
        range.setStart(end.endContainer, end.endOffset)
        const box = range.getBoundingClientRect()
        const view = el.getBoundingClientRect()
        const text = end.endContainer.textContent!
        return { top: el.scrollTop, seen: box.top >= view.top && box.bottom <= view.bottom, line: text.slice(text.lastIndexOf('\n', end.endOffset - 1) + 1).split(' ')[0] }
      })
    /** the line that begins with `name`, scrolled to near an edge of the view and clicked at its start */
    const click = async (name: string, edge: 'top' | 'bottom' = 'bottom') => {
      const x = await scroller.evaluate(async (sc, [name, edge]) => {
        const find = () => {
          const walk = sc.ownerDocument.createTreeWalker(sc, NodeFilter.SHOW_TEXT)
          let n = walk.nextNode() as Text | null
          while (n && !n.data.includes(`${name} and`)) n = walk.nextNode() as Text | null
          return n
        }
        // (only the pages near the view are drawn: go down until the one with the line is)
        let n = find()
        for (sc.scrollTop = 0; !n; sc.scrollTop += 400) {
          await new Promise((r) => setTimeout(r, 200))
          n = find()
        }
        const range = sc.ownerDocument.createRange()
        range.setStart(n!, n!.data.indexOf(`${name} and`))
        range.setEnd(n!, n!.data.indexOf(`${name} and`) + 1)
        sc.scrollTop += range.getBoundingClientRect()[edge] - sc.getBoundingClientRect()[edge] + (edge === 'top' ? -20 : 20)
        await new Promise((r) => setTimeout(r, 300))
        const box = range.getBoundingClientRect()
        const view = sc.getBoundingClientRect()
        return { x: box.left - view.left + 1, y: box.top - view.top + box.height / 2 }
      }, [name, edge] as const)
      await scroller.click({ position: x })
      await v.page.waitForTimeout(150)
    }
    const press = async (key: string) => {
      await v.page.keyboard.press(key)
      await v.page.waitForTimeout(150)
      return at()
    }
    return { v, at, click, press }
  }

  test('<office-viewer> in a frame: Home and End on a Mac keep the caret and the view (#1163)', async () => {
    const { v, at, click, press } = await longFramed(true)
    await click('z5')
    const { top } = await at()
    for (const key of ['End', 'Home', 'End', 'Shift+Home', 'Home', 'Shift+End']) {
      const now = await press(key)
      expect({ key, top: now.top, seen: now.seen, line: now.line }).toEqual({ key, top, seen: true, line: 'z5' })
    }
    expect(v.errors).toEqual([])
  })

  test('<office-viewer> in a frame: the arrows over a page break, in a paragraph and in a cell, keep the caret in view (#1160)', async () => {
    const { v, at, click, press } = await longFramed(false)
    // back from the first line of the paragraph's second page, and down the column of a cell into its second page
    for (const [from, edge, key, to, way] of [
      ['z15', 'top', 'ArrowLeft', 'z14', -1],
      ['a14', 'bottom', 'ArrowDown', 'a15', 1],
    ] as const) {
      await click(from, edge)
      const before = await at()
      expect(before.line).toBe(from)
      const now = await press(key)
      expect({ line: now.line, seen: now.seen }).toEqual({ line: to, seen: true })
      // the other page is a gap away, not at an end of the file
      expect((now.top - before.top) * way).toBeGreaterThan(50)
      expect((now.top - before.top) * way).toBeLessThan(400)
    }
    expect(v.errors).toEqual([])
  })

  for (const kind of ['docx', 'pptx'] as const)
    test(`<office-viewer>: keys pressed without a pause act one after the other (${kind}) (#1160)`, async () => {
      const { v, wc } = await editing(kind, false)
      let at = wc.locator('[data-pa="0"]')
      if (kind === 'docx') await at.click()
      else await textBox(v, wc).then(() => (at = wc.locator('.de-txt-edit [data-pa="0"]')))
      await v.page.keyboard.press('ControlOrMeta+a')
      await v.page.keyboard.press(kind === 'docx' ? 'ArrowLeft' : 'ArrowRight')
      if (kind === 'docx') await at.click()
      await v.page.keyboard.press('End')
      const was = await at.innerText()
      await v.page.keyboard.type(' abcdefgh')
      await v.page.keyboard.press('ArrowLeft')
      await v.page.keyboard.press('ArrowLeft')
      await v.page.keyboard.type('12')
      await v.page.keyboard.press('Backspace')
      await v.page.keyboard.press('ArrowRight')
      await v.page.keyboard.type('>')
      await reads(v, at, `${was} abcdef1g>h`)
      expect(v.errors).toEqual([])
    })
})

import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import type { Block, DocxMeta } from '../src/core/docx/types'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para, wordPart } from '../test/docx-builder'
import { EMU_CM as CM, geom, ln, picture, redBlue, shape, solid, txbx } from '../test/shapes-fixtures'
import { useBrowser, viewer } from './harness'

useBrowser()

const SHOTS = process.env.E2E_SHOTS

async function metaOf(bytes: Uint8Array): Promise<DocxMeta> {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(new Blob([bytes as BlobPart]), {})
  await engine.call('docx.start', [])
  return events.filter((e) => e.event === 'docx:meta').at(-1)!.data
}
const lineOf = (b: Block | undefined) => (b?.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? r.text : r.t === 'field' ? `{${r.kind}}` : '')).join('') : '')

/** scrolls the document until page `n` is rendered */
async function showPage(v: Awaited<ReturnType<typeof viewer>>, n: number) {
  for (let i = 0; i < 40 && !(await v.page.locator(`.de-page[data-page="${n}"]`).count()); i++) {
    await v.page.locator('.de-scroll').evaluate((el) => el.scrollBy(0, 400))
    await v.page.waitForTimeout(60)
  }
  const p = v.page.locator(`.de-page[data-page="${n}"]`)
  await p.scrollIntoViewIfNeeded()
  return p
}

const open = async () => {
  const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  await v.page.waitForFunction(() => window.__events.some((e) => e.type === 'load'))
  await v.page.waitForTimeout(500)
  return v
}

describe('docx header & footer', () => {
  test('double-click the footer, page numbers "Trang 1/5", shown on every page, saved, undone', async () => {
    const v = await open()
    const page2 = await showPage(v, 2)
    // its bottom margin in view
    await page2.evaluate((el) => el.scrollIntoView({ block: 'end' }))
    await v.page.waitForTimeout(100)
    const box = (await page2.boundingBox())!
    await v.page.mouse.dblclick(box.x + box.width / 2, box.y + box.height - 20)
    const dlg = v.page.locator('form[aria-label="Header and footer"]')
    await dlg.waitFor()
    expect(await dlg.locator('[role=tab][aria-selected=true]').innerText()).toBe('Footer')
    await dlg.locator('select[aria-label="Page number preset"]').selectOption({ label: 'Bottom center: Trang 1/5 (Vietnamese)' })
    await dlg.getByRole('button', { name: 'Apply' }).click()
    await v.page.waitForTimeout(500)

    const total = await v.page.locator('.de-page').count()
    const footer2 = (await page2.locator('.de-hf').last().innerText()).trim()
    expect(footer2).toMatch(/^Trang 2\/\d+$/)
    expect(Number(footer2.split('/')[1])).toBeGreaterThanOrEqual(total)
    if (SHOTS) await v.page.screenshot({ path: `${SHOTS}/footer-page-numbers.png` })

    const m = await metaOf((await v.save()).bytes)
    expect(lineOf(m.footer?.[0])).toBe('Trang {PAGE}/{NUMPAGES}')

    await v.btn('Undo').click()
    await v.page.waitForTimeout(500)
    expect((await page2.locator('.de-hf').last().innerText()).trim()).not.toMatch(/^Trang/)
    expect(v.errors).toEqual([])
  })

  test('header text from the toolbar, different first page', async () => {
    const v = await open()
    await v.btn('Header & footer').click()
    const dlg = v.page.locator('form[aria-label="Header and footer"]')
    await dlg.locator('textarea').fill('CÔNG TY ABC — Báo cáo quý')
    await dlg.getByText('Right', { exact: true }).click()
    await dlg.getByText('Different first page').click()
    await dlg.getByRole('tab', { name: 'First page header' }).click()
    await dlg.locator('textarea').fill('')
    await dlg.getByRole('button', { name: 'Apply' }).click()
    await v.page.waitForTimeout(500)
    const p1 = await v.page.locator('.de-page[data-page="1"] .de-hf').allInnerTexts()
    expect(p1.join(' ')).not.toContain('CÔNG TY ABC')
    const p2 = await showPage(v, 2)
    expect(await p2.locator('.de-hf').first().innerText()).toContain('CÔNG TY ABC — Báo cáo quý')
    const m = await metaOf((await v.save()).bytes)
    expect(m.titlePg).toBe(true)
    expect(lineOf(m.header?.[0])).toBe('CÔNG TY ABC — Báo cáo quý')
    expect(m.header?.[0].t === 'p' && m.header[0].ps.align).toBe('right')
    expect(v.errors).toEqual([])
  })
})

/** three sections (#204, #208): A4 portrait, Letter landscape, A5; the third takes the second's header */
const sections = () => {
  const ref = (tag: string, id: string) => `<w:${tag}Reference w:type="default" r:id="${id}"/>`
  const paper = (w: number, h: number) => `<w:pgSz w:w="${w}" w:h="${h}"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>`
  const fld = (instr: string) => `<w:fldSimple w:instr=" ${instr} "><w:r><w:t>1</w:t></w:r></w:fldSimple>`
  const part = (tag: 'hdr' | 'ftr', inner: string) => wordPart(tag, `<w:p>${inner}</w:p>`)
  const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
  const first = `<w:sectPr>${ref('header', 'h1')}${ref('footer', 'f1')}${paper(11906, 16838)}<w:pgNumType w:fmt="lowerRoman" w:start="5"/></w:sectPr>`
  const second = `<w:sectPr>${ref('header', 'h2')}<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`
  const rel = (id: string, kind: 'header' | 'footer') => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}" Target="${id}.xml"/>`
  return bareDocx(`${para('one')}<w:p><w:pPr>${first}</w:pPr></w:p>${para('two')}<w:p><w:pPr>${second}</w:pPr></w:p>${para('three')}`, {
    sectPr: `${paper(8391, 11906)}<w:pgNumType w:start="1"/>`,
    files: {
      'word/h1.xml': part('hdr', run('Cover header')),
      'word/h2.xml': part('hdr', run('Body header')),
      'word/f1.xml': part('ftr', `${fld('PAGE \\* ROMAN')}${run(' and ')}${fld('PAGE')}${run(' of ')}${fld('NUMPAGES \\* roman')}${run(', section of ')}${fld('SECTIONPAGES')}`),
    },
    rels: rel('h1', 'header') + rel('h2', 'header') + rel('f1', 'footer'),
  })
}

async function openBuilt(blob: Blob) {
  const v = await viewer({ editable: true, onSave: true }, { wait: false })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'sections.docx', zoom: 0.5 }), b64)
  await v.ready('docx')
  await v.page.waitForFunction(() => /Page \d+ of 3 ·/.test(document.querySelector('.de-bar .de-status')?.textContent ?? ''))
  await v.page.locator('.de-page[data-page="3"] .de-hf').first().waitFor()
  return v
}

/** of each page: its paper (px at zoom 1), its header and footer */
const pagesOf = (v: Awaited<ReturnType<typeof viewer>>) =>
  v.page.locator('.de-page').evaluateAll((els) =>
    els.map((pg) => {
      const inner = pg.querySelector<HTMLElement>('.de-page-inner')!
      const hf = (bottom: boolean) => [...inner.querySelectorAll<HTMLElement>('.de-hf')].find((e) => !!e.style.bottom === bottom)?.textContent ?? ''
      return [inner.offsetWidth, inner.offsetHeight, hf(false), hf(true)]
    }),
  )

describe('docx sections', () => {
  test('each page has the paper, header, footer and page number of its section', async () => {
    const v = await openBuilt(await sections())
    expect(await pagesOf(v)).toEqual([
      [794, 1123, 'Cover header', 'V and v of iii, section of 1'],
      // (the footer is the section before's; numbers go on in digits from a section that sets no format)
      [1056, 816, 'Body header', 'VI and 6 of iii, section of 1'],
      [559, 794, 'Body header', 'I and 1 of iii, section of 1'],
    ])
    // paper of three sizes is printed as three
    await v.page.evaluate(() => {
      ;(window as any).__printed = null
      new MutationObserver((ms) => {
        for (const m of ms)
          for (const n of m.addedNodes) {
            if ((n as HTMLElement).tagName !== 'IFRAME') continue
            const w = (n as HTMLIFrameElement).contentWindow!
            w.print = () => {
              ;(window as any).__printed = '<!doctype html>' + w.document.documentElement.outerHTML
            }
            w.document.execCommand = () => false
          }
      }).observe(document.body, { childList: true })
    })
    await v.page.keyboard.press('ControlOrMeta+p')
    await v.page.waitForFunction(() => (window as any).__printed, null, { timeout: 30_000 })
    const sheet = await v.ctx.newPage()
    await sheet.setContent(await v.page.evaluate(() => (window as any).__printed))
    const pdf = (await sheet.pdf({ preferCSSPageSize: true, printBackground: true })).toString('latin1')
    const boxes = [...pdf.matchAll(/\/MediaBox \[0 0 ([\d.]+) ([\d.]+)\]/g)].map((m) => [Math.round(Number(m[1])), Math.round(Number(m[2]))])
    expect(boxes).toEqual([
      [595, 842],
      [792, 612],
      [420, 595],
    ])
    expect(v.errors).toEqual([])
  })

  test('a header is edited where it is shown only if the editor writes that part', async () => {
    const v = await openBuilt(await sections())
    const header = (n: number) => v.page.locator(`.de-page[data-page="${n}"] .de-hf`).first()
    const dlg = v.page.locator('form[aria-label="Header and footer"]')
    // the first section's own header: the editor writes the parts of the last section only, so nothing opens
    // (the zones over the margins take the double click: the footer is the last section's part on every page)
    expect(await v.page.locator('.de-page[data-page="1"] .de-hf-zone').evaluateAll((z) => z.map((e) => e.getAttribute('title')))).toEqual(['Double-click to edit the footer'])
    await header(1).dblclick({ force: true })
    // the header the second section shows is the last section's too: edited there
    await header(2).dblclick({ force: true })
    await dlg.waitFor()
    expect(await dlg.locator('textarea').inputValue()).toBe('Body header')
    await dlg.locator('textarea').fill('Edited header')
    await dlg.getByRole('button', { name: 'Apply' }).click()
    await v.page.waitForFunction(() => document.querySelector('.de-page[data-page="2"] .de-hf')?.textContent === 'Edited header')
    expect((await pagesOf(v)).map((p) => p[2])).toEqual(['Cover header', 'Edited header', 'Edited header'])
    const saved = new OpcPackage(await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes as BlobPart]))))
    expect(await saved.text('word/h1.xml')).toContain('Cover header')
    expect(await saved.text('word/h2.xml')).toContain('Edited header')
    expect(v.errors).toEqual([])
  })
})

describe('docx header of several looks (#184)', () => {
  const p = (jc: string, rPr: string, text: string) => `<w:p><w:pPr><w:jc w:val="${jc}"/></w:pPr><w:r><w:rPr>${rPr}</w:rPr><w:t>${text}</w:t></w:r></w:p>`
  const ACME = p('center', '<w:b/><w:sz w:val="28"/>', 'ACME draft')
  const INTERNAL = p('right', '<w:i/><w:color w:val="C00000"/>', 'Internal only')
  const doc = (body: string, wide = 12240) =>
    bareDocx(para('one') + para('two', '<w:pageBreakBefore/>'), {
      // (two pages in view at once)
      sectPr: `<w:headerReference w:type="default" r:id="h1"/><w:pgSz w:w="${wide}" w:h="5000"/>`,
      files: { 'word/h1.xml': wordPart('hdr', body) },
      rels: '<Relationship Id="h1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="h1.xml"/>',
    })
  const openDoc = async (body = ACME + INTERNAL, wide?: number) => {
    const v = await viewer({ editable: true, onSave: true }, { wait: false })
    const b64 = Buffer.from(await (await doc(body, wide)).arrayBuffer()).toString('base64')
    await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'looks.docx' }), b64)
    await v.ready('docx')
    await v.page.locator('.de-page[data-page="1"] .de-hf').first().waitFor({ state: 'attached' })
    const dlg = v.page.locator('form[aria-label="Header and footer"]')
    const part = async () => new OpcPackage(await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes as BlobPart])))).text('word/h1.xml')
    return { v, dlg, part }
  }

  test('a letter typed in one line changes that line alone; undone, the part is as it was', async () => {
    const { v, dlg, part } = await openDoc()
    await v.page.locator('.de-page[data-page="1"] .de-hf').first().dblclick({ force: true })
    await dlg.waitFor()
    // the lines have no alignment, weight and size in common: none is shown as chosen
    expect(await dlg.locator('input[type=radio]:checked').count()).toBe(0)
    expect(await dlg.getByLabel('Bold').evaluate((el: HTMLInputElement) => [el.checked, el.indeterminate])).toEqual([false, true])
    expect(await dlg.getByLabel('Font size (pt)').inputValue()).toBe('')
    await dlg.locator('textarea').fill('ACME draft\nInternal only!')
    await dlg.getByRole('button', { name: 'Apply' }).click()
    await v.page.waitForFunction(() => document.querySelector('.de-page .de-hf')?.textContent?.includes('only!'))
    expect(await v.page.locator('.de-page[data-page="1"] .de-hf').first().locator('p, .de-p').evaluateAll((els) => els.map((e) => getComputedStyle(e).textAlign))).toEqual(['center', 'right'])
    const xml = await part()
    expect(xml).toContain(ACME)
    expect(xml).toContain(INTERNAL.replace('only', 'only!'))
    await v.btn('Undo').click()
    await v.page.waitForFunction(() => !document.querySelector('.de-page .de-hf')?.textContent?.includes('only!'))
    expect(await part()).toContain(ACME + INTERNAL)
    expect(v.errors).toEqual([])
  })

  test('a control set goes on every line, the others on none; a preset has its own alignment', async () => {
    const { v, dlg, part } = await openDoc()
    await v.btn('Header & footer').click()
    await dlg.getByText('Center', { exact: true }).click()
    await dlg.getByRole('button', { name: 'Apply' }).click()
    await v.page.waitForTimeout(300)
    expect(await part()).toContain(ACME + INTERNAL.replace('"right"', '"center"'))
    await v.btn('Header & footer').click()
    expect(await dlg.locator('input[type=radio]:checked').count()).toBe(1)
    await dlg.locator('select[aria-label="Page number preset"]').selectOption({ label: 'Top right: 1' })
    await dlg.getByRole('button', { name: 'Apply' }).click()
    await v.page.waitForTimeout(300)
    const m = await metaOf((await v.save()).bytes)
    expect(m.header?.map((b) => [lineOf(b), b.t === 'p' && b.ps.align])).toEqual([['{PAGE}', 'right']])
    expect(v.errors).toEqual([])
  })

  test('a size taken away, a preset, and all of the text deleted, in a header with a shape', async () => {
    const shape = '<w:p><w:r><w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" id="r1" style="width:40pt;height:20pt" fillcolor="red"/></w:pict></w:r></w:p>'
    const { v, dlg, part } = await openDoc(p('left', '', '') + p('right', '<w:i/><w:sz w:val="28"/>', 'Internal only') + shape)
    const apply = async (change: () => Promise<unknown>) => {
      await v.btn('Header & footer').click()
      await change()
      await dlg.getByRole('button', { name: 'Apply' }).click()
      await v.page.waitForTimeout(300)
      return part()
    }
    const size = dlg.getByLabel('Font size (pt)')
    const area = dlg.locator('textarea')
    const small = await apply(async () => {
      expect(await size.inputValue()).toBe('14')
      await size.fill('')
    })
    expect(small).toContain(p('right', '<w:i/>', 'Internal only'))
    // (it is at the right already, but the line it goes in is not)
    const numbered = await apply(async () => {
      expect(await dlg.getByLabel('Right', { exact: true }).isChecked()).toBe(true)
      await dlg.locator('select[aria-label="Page number preset"]').selectOption({ label: 'Top right: 1' })
    })
    expect(numbered).toContain('PAGE')
    expect(numbered).not.toContain('Internal')
    expect(numbered).toMatch(/<w:jc w:val="right"\/>(?:(?!<\/w:p>).)*PAGE/)
    expect(numbered).toContain('<v:rect')
    // all of the text deleted takes the shape along
    const typeText = (text: string) =>
      apply(async () => {
        expect(await dlg.locator('.de-dialog-note').innerText()).toContain('To remove them, delete all of the text and apply.')
        await area.fill(text)
      })
    expect(await typeText('')).not.toMatch(/PAGE|<v:rect/)
    await v.btn('Undo').click()
    await v.page.waitForTimeout(300)
    expect(await part()).toBe(numbered)
    expect(v.errors).toEqual([])
  })

  test('a header of a shape alone keeps it when Apply is pressed; a word typed, applied and deleted takes it out', async () => {
    const shape = '<w:p><w:r><w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" id="r1" style="width:40pt;height:20pt" fillcolor="red"/></w:pict></w:r></w:p>'
    const { v, dlg, part } = await openDoc(shape)
    const apply = async (change: () => Promise<unknown>) => {
      await v.btn('Header & footer').click()
      await change()
      await dlg.getByRole('button', { name: 'Apply' }).click()
      await v.page.waitForTimeout(300)
      return part()
    }
    const area = dlg.locator('textarea')
    expect(await apply(async () => {})).toContain(shape)
    // (centered, without a text)
    expect(await apply(() => dlg.getByText('Center', { exact: true }).click())).toContain('<v:rect')
    const typed = await apply(() => area.fill('typed'))
    expect(typed).toContain('typed')
    expect(typed).toContain('<v:rect')
    expect(await apply(() => area.fill(''))).not.toMatch(/typed|<v:rect/)
    expect(v.errors).toEqual([])
  })

  test('what each page works out in a field over several lines shows, also after another line of it is changed', async () => {
    const r = (x: string) => `<w:r>${x}</w:r>`
    const mark = (type: string) => r(`<w:fldChar w:fldCharType="${type}"/>`)
    const t = (x: string) => r(`<w:t xml:space="preserve">${x}</w:t>`)
    const code = (x: string) => r(`<w:instrText xml:space="preserve"> ${x} </w:instrText>`)
    const page = mark('begin') + code('PAGE') + mark('separate') + t('8') + mark('end')
    const sum = mark('begin') + code('=') + page + code('+ 40') + mark('separate') + t('48') + mark('end')
    const { v, dlg, part } = await openDoc(`<w:p>${mark('begin')}${code('HYPERLINK "https://a.example"')}${mark('separate')}${t('Page ')}${page}${t(', ')}${sum}</w:p><w:p>${t('Address')}${mark('end')}</w:p>`)
    const shows = (addr: string) =>
      v.page.waitForFunction((want) => [...document.querySelectorAll('.de-page .de-hf')].map((e) => e.textContent!.replaceAll('\u00a0', ' ')).join('|') === want, [1, 2].map((n) => `Page ${n}, ${40 + n}${addr}`).join('|'))
    await shows('Address')
    await v.btn('Header & footer').click()
    const area = dlg.locator('textarea')
    const was = await area.inputValue()
    expect(was).toEndWith('\nAddress')
    await area.fill(was.replace('Address', 'Road'))
    await dlg.getByRole('button', { name: 'Apply' }).click()
    await shows('Road')
    expect(await part()).not.toContain('HYPERLINK')
    expect(v.errors).toEqual([])
  })

  test.each([['Letter', 12240], ['A4', 11906]])('the three columns of Word on %s: tabs in the dialog, each text at its place of the page, after an edit too', async (_, wide) => {
    const col = (text: string) => `<w:sdt><w:sdtPr><w:temporary/><w:showingPlcHdr/></w:sdtPr><w:sdtContent><w:r><w:t>${text}</w:t></w:r></w:sdtContent></w:sdt>`
    const to = (side: string) => `<w:r><w:ptab w:relativeTo="margin" w:alignment="${side}" w:leader="none"/></w:r>`
    const { v, dlg, part } = await openDoc(`<w:p>${col('Left')}${to('center')}${col('Center')}${to('right')}${col('Page ')}<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>`, wide)
    /** whether each text is at its place: the left edge, the middle and the right edge of the header, on one line */
    const off = (texts: string[]) =>
      v.page.locator('.de-page[data-page="1"] .de-hf').first().evaluate((hf, texts) => {
        const box = hf.querySelector('.de-p')!.getBoundingClientRect()
        const walk = document.createTreeWalker(hf, NodeFilter.SHOW_TEXT)
        const at: number[] = []
        const tops: number[] = []
        for (let n = walk.nextNode(); n; n = walk.nextNode()) {
          const i = texts.indexOf(n.textContent!)
          if (i < 0) continue
          const r = document.createRange()
          r.selectNodeContents(n)
          const b = r.getBoundingClientRect()
          at[i] = Math.round([b.left - box.left, (b.left + b.right - box.left - box.right) / 2, b.right - box.right][i])
          tops[i] = Math.round(b.top - box.top)
        }
        return at.map((x, i) => (Math.abs(x) < 3 && tops[i] === tops[0] ? true : [x, tops[i]]))
      }, texts)
    await v.page.waitForTimeout(300)
    expect(await off(['Left', 'Center', '1'])).toEqual([true, true, true])
    await v.btn('Header & footer').click()
    const area = dlg.locator('textarea')
    expect(await area.inputValue()).toBe('Left\tCenter\tPage {PAGE}')
    if (SHOTS) await v.page.screenshot({ path: `${SHOTS}/columns-dialog.png` })
    await area.fill('Left\tMiddle column\tPage {PAGE}')
    await dlg.getByRole('button', { name: 'Apply' }).click()
    await v.page.waitForFunction(() => document.querySelector('.de-page .de-hf')?.textContent?.includes('Middle column'))
    await v.page.waitForTimeout(300)
    if (SHOTS) await v.page.screenshot({ path: `${SHOTS}/columns-page.png` })
    expect(await off(['Left', 'Middle column', '1'])).toEqual([true, true, true])
    const xml = await part()
    expect([xml.split('<w:ptab ').length, xml.includes('<w:tab/>')]).toEqual([3, false])
    expect(v.errors).toEqual([])
  })
})

/** a header and a footer with one object of each kind a header draws (#1132) */
async function openDrawn() {
  const { files, rels, types } = await redBlue()
  const rel = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`
  const pictureRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rImg', 'image', 'media/rb.png')}</Relationships>`
  const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
  const header = [
    `<w:p>${run('Head ')}<w:fldSimple w:instr=" PAGE ">${run('1')}</w:fldSimple></w:p>`,
    `<w:p>${picture()}</w:p>`,
    `<w:p>${shape(3 * CM, CM, geom('ellipse') + solid('00B050') + ln('000000'))}</w:p>`,
    `<w:p>${shape(4 * CM, CM, geom('rect') + ln('000000'), txbx('in a box'))}</w:p>`,
    `<w:p>${run('floating ')}<w:r><w:pict><v:line from="0,0" to="200pt,0" strokecolor="red" strokeweight="6pt" style="position:absolute"/></w:pict></w:r></w:p>`,
  ].join('')
  const blob = await bareDocx(para('First line') + para('Second line') + para('Third line'), {
    sectPr: `<w:headerReference w:type="default" r:id="h1"/><w:footerReference w:type="default" r:id="f1"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="5760" w:right="1440" w:bottom="2880" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>`,
    files: { ...files, 'word/h1.xml': wordPart('hdr', header), 'word/f1.xml': wordPart('ftr', `<w:p>${picture()}</w:p>`), 'word/_rels/h1.xml.rels': pictureRels, 'word/_rels/f1.xml.rels': pictureRels },
    rels: rels + rel('h1', 'header', 'h1.xml') + rel('f1', 'footer', 'f1.xml'),
    types,
  })
  const v = await viewer({ editable: true, onSave: true }, { wait: false })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'hf.docx' }), b64)
  await v.ready('docx')
  await v.page.locator('.de-hf img').nth(1).waitFor()
  await v.page.waitForTimeout(300)
  return v
}

const OBJECTS = { picture: '.de-hf img >> nth=0', shape: '.de-hf .de-ddgm[data-drawn]:not(.de-float)', 'text box': '.de-hf .de-tbox', floating: '.de-hf .de-float', 'footer picture': '.de-hf img >> nth=1' }

describe('docx: a press on an object of a header or footer', () => {
  const body = (v: Awaited<ReturnType<typeof viewer>>) => v.page.locator('.de-page-body .de-p').allInnerTexts()
  const lines = ['First line', 'Second line', 'Third line']
  /** the middle of `sel`, where the pointer meets the zone or the page, not the object */
  const middle = async (v: Awaited<ReturnType<typeof viewer>>, sel: string) => {
    await v.page.locator(sel).first().scrollIntoViewIfNeeded()
    const b = (await v.page.locator(sel).first().boundingBox())!
    return [b.x + b.width / 2, b.y + b.height / 2] as const
  }
  const keys = async (v: Awaited<ReturnType<typeof viewer>>) => {
    await v.page.keyboard.press('Delete')
    await v.page.keyboard.press('Backspace')
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('x')
    await v.page.keyboard.press('ControlOrMeta+b')
    await v.page.waitForTimeout(200)
  }

  test('leaves no caret, for a key or a command; Undo, Find and the double click still work', async () => {
    const v = await openDrawn()
    for (const [name, sel] of Object.entries(OBJECTS)) {
      for (const how of ['click', 'shift', 'right'] as const) {
        await v.selectText('Second line', 'end')
        await v.page.waitForTimeout(100)
        const at = await middle(v, sel)
        if (how === 'shift') await v.page.keyboard.down('Shift')
        await v.page.mouse.click(...at, { button: how === 'right' ? 'right' : 'left' })
        if (how === 'shift') await v.page.keyboard.up('Shift')
        if (how === 'right') await v.page.keyboard.press('Escape')
        await v.page.waitForTimeout(100)
        await keys(v)
        expect([name, how, await body(v)]).toEqual([name, how, lines])
        expect(await v.page.evaluate(() => getSelection()!.rangeCount && !!getSelection()!.anchorNode?.parentElement?.closest('.de-page-body'))).toBeFalsy()
      }
    }
    // the keyboard stayed with the text
    await v.selectText('Second line', 'end')
    await v.page.keyboard.type('!')
    await v.page.waitForTimeout(200)
    await v.page.mouse.click(...(await middle(v, OBJECTS.picture)))
    await v.page.keyboard.press('ControlOrMeta+f')
    await v.page.locator('.de-find input').waitFor()
    await v.page.keyboard.press('Escape')
    await keys(v)
    expect(await body(v)).toEqual(['First line', 'Second line!', 'Third line'])
    await v.page.mouse.click(...(await middle(v, OBJECTS.picture)))
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect(await body(v)).toEqual(lines)
    await v.page.mouse.dblclick(...(await middle(v, OBJECTS.picture)))
    await v.page.locator('form[aria-label="Header and footer"]').waitFor()
    expect(v.errors).toEqual([])
  })

  test('the arrow and page keys bring no caret back at the start: they scroll', async () => {
    const v = await openDrawn()
    for (const key of ['ArrowDown', 'ArrowRight', 'End', 'PageDown', 'Home', 'ArrowUp', 'Shift+ArrowDown', 'ControlOrMeta+ArrowRight']) {
      await v.selectText('Second line', 'end')
      await v.page.mouse.click(...(await middle(v, OBJECTS.picture)))
      const top = () => v.page.locator('.de-scroll').evaluate((e) => e.scrollTop)
      const was = await top()
      await v.page.keyboard.press(key)
      await v.page.keyboard.type('q')
      await v.page.waitForTimeout(200)
      expect([key, await body(v)]).toEqual([key, lines])
      if (key === 'ArrowDown' || key === 'PageDown') expect(await top()).toBeGreaterThan(was)
      await v.page.locator('.de-scroll').evaluate((e) => e.scrollTo(0, 0))
    }
    // a click in the text is a caret again
    await v.page.mouse.click(...(await middle(v, '.de-page-body .de-p >> nth=1')))
    await v.page.keyboard.press('End')
    await v.page.keyboard.type('!')
    await v.page.waitForTimeout(200)
    expect(await body(v)).toEqual(['First line', 'Second line!', 'Third line'])
    expect(v.errors).toEqual([])
  })

  /** a picture in the header of a document of several pages: not all of them are drawn at once */
  async function openLong() {
    const { files, rels, types } = await redBlue()
    const rel = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`
    const blob = await bareDocx(para('First line') + Array.from({ length: 160 }, (_, i) => para(`filler ${i}`)).join(''), {
      sectPr: `<w:headerReference w:type="default" r:id="h1"/><w:pgSz w:w="12240" w:h="15840"/>`,
      files: { ...files, 'word/h1.xml': wordPart('hdr', `<w:p>${picture()}</w:p>`), 'word/_rels/h1.xml.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rImg', 'image', 'media/rb.png')}</Relationships>` },
      rels: rels + rel('h1', 'header', 'h1.xml'),
      types,
    })
    const v = await viewer({ editable: true, onSave: true }, { wait: false })
    await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'long.docx' }), b64)
    await v.ready('docx')
    await v.page.locator('.de-hf img').first().waitFor()
    await v.page.waitForTimeout(300)
    return v
  }
  type V = Awaited<ReturnType<typeof viewer>>
  const all = ['First line', ...Array.from({ length: 160 }, (_, i) => `filler ${i}`)]
  /** the text of each paragraph as saved (not all of them are drawn) */
  const saved = async (v: V) => {
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes as BlobPart]))))
    const xml = await pkg.text('word/document.xml')
    return [...xml.matchAll(/<w:p[ >].*?<\/w:p>/gs)].map((p) => [...p[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((t) => t[1]).join(''))
  }
  const scrollTop = (v: V) => v.page.locator('.de-scroll').evaluate((e) => e.scrollTop)
  const wheel = async (v: V, y: number) => {
    await v.page.mouse.wheel(0, y)
    await v.page.waitForTimeout(500)
  }
  /** a press on the picture of the first page's header, from the top */
  const onPicture = async (v: V) => {
    await v.page.locator('.de-scroll').evaluate((e) => e.scrollTo(0, 0))
    await v.page.waitForTimeout(400)
    await v.page.mouse.click(...(await middle(v, '.de-hf img >> nth=0')))
  }
  const selected = (v: V) => v.page.evaluate(() => getSelection()!.toString())
  /** a paragraph drawn in the middle of what is in view */
  const inView = (v: V) =>
    v.page.evaluate(() => {
      const view = document.querySelector('.de-scroll')!.getBoundingClientRect()
      const p = [...document.querySelectorAll('.de-page-body .de-p')].find((e) => e.getBoundingClientRect().top > view.top + 40 && e.getBoundingClientRect().bottom < view.bottom)!
      const r = p.getBoundingClientRect()
      return { text: p.textContent!, x: r.left + 20, right: r.right - 5, y: r.top + r.height / 2 }
    })

  test('pages scrolled after it, no key edits, selects or moves a caret; a click in the text brings it back', async () => {
    const v = await openLong()
    const cases: [string, () => Promise<unknown>][] = [
      ['Delete at the end', async () => (await wheel(v, 30000), await v.page.keyboard.press('Delete'))],
      ['a letter at the end', async () => (await wheel(v, 30000), await v.page.keyboard.type('q'))],
      ['there and back', async () => (await wheel(v, 30000), await wheel(v, -30000), await v.page.keyboard.type('q'))],
      ['End, Backspace', async () => (await v.page.keyboard.press('End'), await v.page.waitForTimeout(400), await v.page.keyboard.press('Backspace'))],
      ['End, Shift+ArrowUp', async () => (await v.page.keyboard.press('End'), await v.page.waitForTimeout(400), await v.page.keyboard.press('Shift+ArrowUp'), expect(await selected(v)).toBe(''), await v.page.keyboard.type('q'))],
      ['End, Home, Shift+PageDown', async () => (await v.page.keyboard.press('End'), await v.page.keyboard.press('Home'), await v.page.waitForTimeout(400), await v.page.keyboard.press('Shift+PageDown'), expect(await selected(v)).toBe(''), await v.page.keyboard.type('q'))],
      ['Shift and page keys after a scroll', async () => {
        await wheel(v, 30000)
        for (const key of ['Shift+ArrowUp', 'Shift+PageUp', 'Shift+PageDown', 'Shift+Home', 'Shift+End', 'Shift+ArrowLeft']) {
          await v.page.keyboard.press(key)
          await v.page.waitForTimeout(150)
          expect([key, await selected(v)]).toEqual([key, ''])
        }
        await v.page.keyboard.type('q')
      }],
      ['paste and cut', async () => (await wheel(v, 30000), await v.page.evaluate(() => navigator.clipboard.writeText('PASTED')), await v.page.keyboard.press('ControlOrMeta+v'), await v.page.keyboard.press('ControlOrMeta+x'))],
      [
        'paste from the menu',
        async () => {
          await v.page.evaluate(() => navigator.clipboard.writeText('PASTED'))
          await v.page.mouse.click(...(await middle(v, '.de-hf img >> nth=0')), { button: 'right' })
          await v.page.getByRole('menuitem', { name: /^Paste/ }).first().click()
        },
      ],
      [
        'an input method',
        async () => {
          const cdp = await v.ctx.newCDPSession(v.page)
          for (const y of [0, 30000]) {
            await wheel(v, y)
            await cdp.send('Input.imeSetComposition', { text: 'vi', selectionStart: 2, selectionEnd: 2 })
            await cdp.send('Input.insertText', { text: 'việt' })
          }
        },
      ],
      [
        'a drag from the picture into the text',
        async () => {
          const from = await middle(v, '.de-hf img >> nth=0')
          const to = await inView(v)
          await v.page.mouse.move(...from)
          await v.page.mouse.down()
          await v.page.mouse.move(to.x, to.y, { steps: 5 })
          await v.page.mouse.up()
          expect(await selected(v)).toBe('')
          await v.page.keyboard.type('q')
        },
      ],
    ]
    for (const [name, run] of cases) {
      await onPicture(v)
      await run()
      await v.page.waitForTimeout(300)
      expect([name, await saved(v)]).toEqual([name, all])
    }
    // Shift+click with no caret puts one there, and selects nothing
    await onPicture(v)
    await wheel(v, 1500)
    const at = await inView(v)
    await v.page.keyboard.down('Shift')
    await v.page.mouse.click(at.x, at.y)
    await v.page.keyboard.up('Shift')
    await v.page.waitForTimeout(200)
    expect(await selected(v)).toBe('')
    await v.page.keyboard.type('Z')
    await v.page.waitForTimeout(300)
    const typed = await saved(v)
    expect([typed.length, typed.filter((x) => x.includes('Z')).map((x) => x.replace('Z', ''))]).toEqual([all.length, [at.text]])
    // Undo works with no caret
    await onPicture(v)
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(400)
    expect(await saved(v)).toEqual(all)
    // a click in the text, after a scroll without a caret, is a caret there
    await onPicture(v)
    await v.page.keyboard.press('End')
    await v.page.waitForTimeout(400)
    expect(await scrollTop(v)).toBeGreaterThan(1000)
    // (the end of the document may show only the empty foot of a last page of a few lines)
    await wheel(v, -600)
    const last = await inView(v)
    // (right of its text: the caret is at its end)
    await v.page.mouse.click(last.right, last.y)
    await v.page.keyboard.type('!')
    await v.page.waitForTimeout(300)
    expect((await saved(v)).filter((x) => x.includes('!'))).toEqual([`${last.text}!`])
    // and so is Select all
    await onPicture(v)
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.type('new')
    await v.page.waitForTimeout(400)
    expect(await saved(v)).toEqual(['new'])
    expect(v.errors).toEqual([])
  })

  test('a word an input method composes stays where it was typed, and takes no caret back there', async () => {
    const v = await openDrawn()
    await v.selectText('Second line', 'end')
    const cdp = await v.ctx.newCDPSession(v.page)
    await cdp.send('Input.imeSetComposition', { text: ' việt', selectionStart: 5, selectionEnd: 5 })
    await v.page.waitForTimeout(100)
    await v.page.mouse.click(...(await middle(v, OBJECTS.picture)))
    await v.page.waitForTimeout(400)
    await keys(v)
    expect(await body(v)).toEqual(['First line', 'Second line việt', 'Third line'])
    expect(v.errors).toEqual([])
  })

  test('the text of the header, a field in it too, still takes the caret to the line beside it', async () => {
    const v = await openDrawn()
    for (const sel of ['.de-hf .de-p >> nth=0', '.de-hf [data-obj]:not([data-drawn]) >> nth=0']) {
      await v.selectText('Third line', 'end')
      await v.page.mouse.click(...(await middle(v, sel)))
      await v.page.waitForTimeout(200)
      await v.page.keyboard.type('x')
      await v.page.waitForTimeout(200)
      expect((await body(v))[0]).toContain('x')
      await v.page.keyboard.press('ControlOrMeta+z')
      await v.page.waitForTimeout(200)
    }
    expect(v.errors).toEqual([])
  })
})

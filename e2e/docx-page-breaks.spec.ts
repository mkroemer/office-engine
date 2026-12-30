/** Where the pages of a document end, on screen and in print (#754, #334) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

// every line 12 pt (16 px): the text area of a letter page holds 54 of them
const serve = async (body: string, parts = {}) => {
  const blob = await bareDocx(body, { pPrDefault: '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>', ...parts })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true }, { viewport: { width: 1400, height: 3000 } })
}
const before = (n: number) => Array.from({ length: n }, (_, i) => para(`p${i}`)).join('')
/** the page number each of `texts` is shown on (every page is drawn once scrolled to: the documents here are short) */
const pagesOfTexts = (v: Viewer, texts: string[]) =>
  v.page.evaluate((texts) => texts.map((t) => Number([...document.querySelectorAll('.de-pages [data-pa]')].find((e) => e.textContent === t)?.closest<HTMLElement>('.de-page')?.dataset.page)), texts)

/** the print document of the viewer, and how many sheets the browser makes of it */
async function printed(v: Viewer) {
  await v.page.evaluate(() => {
    ;(window as any).__printed = null
    new MutationObserver((ms) => {
      for (const m of ms)
        for (const n of m.addedNodes) {
          if ((n as HTMLElement).tagName !== 'IFRAME') continue
          const w = (n as HTMLIFrameElement).contentWindow!
          w.print = () => {
            const d = w.document
            ;(window as any).__printed = { html: d.documentElement.outerHTML, pages: d.querySelectorAll('.de-print-page').length, tall: d.querySelectorAll('.de-print-tall').length }
          }
          w.document.execCommand = () => false
        }
    }).observe(document.body, { childList: true })
  })
  await v.page.keyboard.press('ControlOrMeta+p')
  await v.page.waitForFunction(() => (window as any).__printed, null, { timeout: 30_000 })
  const out = (await v.page.evaluate(() => (window as any).__printed)) as { html: string; pages: number; tall: number }
  const sheet = await v.ctx.newPage()
  // (its styles and pictures are the fixture's: loaded from there)
  await sheet.goto(v.page.url())
  await sheet.setContent(out.html, { waitUntil: 'load' })
  // (the text of a sheet as high as the paper that reaches past its foot is cut off: on no sheet)
  const cut = await sheet.evaluate(() =>
    [...document.querySelectorAll('.de-print-page:not(.de-print-tall)')].flatMap((page) => {
      const foot = page.getBoundingClientRect().bottom
      return [...page.querySelectorAll('.de-page-body [data-o], .de-page-body .de-p')].filter((e) => e.textContent!.replace(/\u200b/g, '').trim() && e.getBoundingClientRect().bottom > foot + 1).map((e) => e.textContent!)
    }),
  )
  const pdf = (await sheet.pdf({ preferCSSPageSize: true, printBackground: true })).toString('latin1')
  await sheet.close()
  return { ...out, cut, sheets: pdf.match(/\/Type\s*\/Page\b(?!s)/g)?.length ?? 0 }
}

test('rows that keep with the next stay together on screen (#754)', async () => {
  const cell = (t: string) => `<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>${t}</w:t></w:r></w:p></w:tc></w:tr>`
  const tbl = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${cell('Title')}${cell('Sign')}${cell('Name')}</w:tbl>`
  const v = await serve(before(52) + tbl + para('End'))
  await v.page.waitForFunction(() => document.querySelector('.de-pages')!.textContent!.includes('Name'))
  expect(await pagesOfTexts(v, ['p51', 'Title', 'Sign', 'Name', 'End'])).toEqual([1, 2, 2, 2, 2])
  expect(v.errors).toEqual([])
})

const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP8z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const picture = (wIn: number, hIn: number) =>
  `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="${wIn * 914400}" cy="${hIn * 914400}"/><wp:docPr id="1" name="p"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip xmlns:r="${R}" r:embed="rIdPic"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="${wIn * 914400}" cy="${hIn * 914400}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`

test('a picture higher than the page: printed on as many sheets as there are pages, none empty (#334)', async () => {
  const v = await serve(`<w:p>${picture(0.3, 0.3)}${picture(0.3, 0.3)}</w:p><w:p>${picture(3.9, 13)}</w:p>${para('after tall')}`, {
    files: { 'word/media/p.png': PNG },
    rels: `<Relationship Id="rIdPic" Type="${R}/image" Target="media/p.png"/>`,
    types: '<Default Extension="png" ContentType="image/png"/>',
  })
  await v.page.locator('.de-pages img').nth(2).waitFor()
  const p = await printed(v)
  expect([p.pages, p.tall, p.sheets]).toEqual([3, 0, 3])
  expect(v.errors).toEqual([])
})

test('nothing but the picture is cut off: text in a table with it, or beside it, stays on a sheet', async () => {
  const pic = (hIn: number) => `<w:p>${picture(3, hIn)}</w:p>`
  const cell = (c: string, tcPr = '') => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${tcPr}</w:tcPr>${c}</w:tc>`
  const tbl = (rows: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows}</w:tbl>`
  const merged = tbl(`<w:tr>${cell(pic(11) + para('cap1') + para('cap2'), '<w:vMerge w:val="restart"/>')}${cell(para('a'))}</w:tr><w:tr>${cell('<w:p/>', '<w:vMerge/>')}${cell(para('b'))}</w:tr>`)
  const exact = tbl(`<w:tr><w:trPr><w:trHeight w:val="20000" w:hRule="exact"/></w:trPr>${cell(para('cap1') + pic(11) + para('cap2'))}${cell(para('a'))}</w:tr>`)
  const beside = `<w:p>${picture(3, 11)}<w:r><w:t>cap1</w:t></w:r></w:p>`
  for (const body of [merged, exact, beside]) {
    const v = await serve(para('x') + body + para('After'), {
      files: { 'word/media/p.png': PNG },
      rels: `<Relationship Id="rIdPic" Type="${R}/image" Target="media/p.png"/>`,
      types: '<Default Extension="png" ContentType="image/png"/>',
    })
    await v.page.locator('.de-pages img').first().waitFor()
    const p = await printed(v)
    expect(p.cut).toEqual([])
    expect(p.html).toContain('cap1')
    expect(v.errors).toEqual([])
  }
})

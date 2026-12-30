/** The color behind the pages of a document (`w:background`): on the page, printed, and kept in the file (#763) */
import { expect, test } from 'bun:test'
import { convert } from '../packages/convert/src/index'
import { bareDocx, para, table, wordPart, type DocxParts } from '../test/docx-builder'
import { EMU_CM, geom, shape, solid, txbx } from '../test/shapes-fixtures'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const DARK = 'rgb(31, 56, 100)'
const WHITE = 'rgb(255, 255, 255)'
const BLACK = 'rgb(0, 0, 0)'

const doc = async (color: string, body: string, parts: DocxParts = {}) =>
  new Uint8Array(await (await bareDocx('', { settings: '<w:displayBackgroundShape/>', ...parts, files: { ...parts.files, 'word/document.xml': wordPart('document', `<w:background w:color="${color}"/><w:body>${body}</w:body>`) } })).arrayBuffer())

const serve = async (color: string, params = {}, body = para('Invitation'), parts: DocxParts = {}) => {
  const b64 = Buffer.from(await doc(color, body, parts)).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', zoom: 1, ...params })
}

/** the color of every page, and that of the element each of the texts is in */
const look = (v: Viewer, ...find: string[]) =>
  v.page.evaluate((find) => {
    const pages = [...document.querySelectorAll('.de-page')]
    const ink = find.map((t) => {
      const w = document.createTreeWalker(pages[0], NodeFilter.SHOW_TEXT)
      for (let n = w.nextNode(); n; n = w.nextNode()) if (n.nodeValue!.includes(t)) return getComputedStyle(n.parentElement!).color
    })
    return { pages: [...new Set(pages.map((p) => getComputedStyle(p).backgroundColor))], ink }
  }, find)

test('the pages have it, and automatic text is white on a dark one, but not over a light fill (#763)', async () => {
  const body = para('Invitation') + `<w:p><w:r><w:rPr><w:color w:val="FFC000"/></w:rPr><w:t>gold</w:t></w:r></w:p>` + table([['cell']], { tcPr: () => '<w:shd w:val="clear" w:fill="DDEEFF"/>' }) + `<w:p><w:r><w:br w:type="page"/></w:r></w:p>` + para('second')
  const v = await serve('1F3864', {}, body)
  expect(await look(v, 'Invitation', 'gold', 'cell')).toEqual({ pages: [DARK], ink: [WHITE, 'rgb(255, 192, 0)', BLACK] })
  expect(v.errors).toEqual([])
})

test('a document whose settings do not have it shown keeps white pages (#763)', async () => {
  const v = await serve('1F3864', {}, undefined, { settings: '' })
  expect(await look(v, 'Invitation')).toEqual({ pages: [WHITE], ink: [BLACK] })
})

test('typed in and saved, the pages keep it (#763)', async () => {
  const v = await serve('1F3864', { editable: true, onSave: true })
  await v.selectText('Invitation', 'end')
  // (the caret can be seen on the page)
  expect(await v.page.evaluate(() => getComputedStyle(getSelection()!.anchorNode!.parentElement!).caretColor)).toBe(WHITE)
  await v.page.keyboard.type(' to all')
  await v.page.waitForTimeout(200)
  expect(await look(v, 'to all')).toEqual({ pages: [DARK], ink: [WHITE] })
  const { bytes } = await v.save()
  const xml = await new OpcPackage(await ZipArchive.open(new BlobSource(new Blob([new Uint8Array(bytes)])))).text('word/document.xml')
  expect(xml).toContain('<w:background w:color="1F3864"/>')
  const again = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(bytes).toString('base64')}`, name: 'again.docx' })
  expect(await look(again, 'to all')).toEqual({ pages: [DARK], ink: [WHITE] })
  expect(v.errors).toEqual([])
})

test('printed, the pages have it (#763)', async () => {
  const v = await serve('1F3864')
  await v.page.evaluate(() => {
    new MutationObserver((ms) => {
      for (const m of ms)
        for (const n of m.addedNodes) {
          if ((n as HTMLElement).tagName !== 'IFRAME') continue
          const w = (n as HTMLIFrameElement).contentWindow!
          w.print = () => {
            const page = w.document.querySelector('.de-print-page .de-page')!
            ;(window as any).__printed = [w.getComputedStyle(page).backgroundColor, w.getComputedStyle(page.querySelector('.de-p span')!).color]
          }
          w.document.execCommand = () => false
        }
    }).observe(document.body, { childList: true })
  })
  await v.menu('Print')
  await v.page.waitForFunction(() => (window as any).__printed, null, { timeout: 30_000 })
  expect(await v.page.evaluate(() => (window as any).__printed)).toEqual([DARK, WHITE])
})

/** a run in the color of the dark page, which can be read on a light fill only; `rPr`: more of its look */
const dark = (text: string, rPr = '') => `<w:r><w:rPr>${rPr}<w:color w:val="1F3864"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
const fill = (hex: string) => `<w:shd w:val="clear" w:fill="${hex}"/>`
const NOTE: DocxParts = {
  files: { 'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="1"><w:p><w:r><w:t>plain note</w:t></w:r></w:p><w:p><w:pPr>${fill('FFFFFF')}</w:pPr>${dark('filled note')}</w:p></w:footnote>`) },
  rels: '<Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>',
  types: '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
}
/** text of automatic color and dark text, on the page and on what is filled over it */
const BODY =
  `<w:p><w:r><w:t>Invitation</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>` +
  `<w:p><w:pPr>${fill('FFFFFF')}</w:pPr>${dark('filled paragraph')}<w:r><w:t>, automatic</w:t></w:r></w:p>` +
  `<w:p><w:r><w:t xml:space="preserve">a run </w:t></w:r>${dark('with a fill', fill('FFFFFF'))}${dark(' and marked', '<w:highlight w:val="yellow"/>')}</w:p>` +
  table([['cell of the page', 'x']], { tcPr: (_, c) => (c ? fill('FFFFFF') : '') }).replace(/<w:r><w:t[^>]*>x<\/w:t><\/w:r>/, dark('filled cell') + '<w:r><w:t>, automatic too</w:t></w:r>') +
  `<w:p>${shape(6 * EMU_CM, EMU_CM, geom('rect') + solid('FFFFFF'), txbx('x').replace(/<w:r><w:t[^>]*>x<\/w:t><\/w:r>/, dark('text box')))}</w:p>`

/** the words of a page, each with whether its color stands out from what is painted behind it */
const readable = (v: Viewer, html: string, words: string[]) =>
  v.page.evaluate(
    ({ html, words }) => {
      const frame = document.body.appendChild(document.createElement('iframe'))
      frame.srcdoc = html
      return new Promise<Record<string, boolean | undefined>>((resolve) => {
        frame.onload = () => {
          const d = frame.contentDocument!
          const light = (css: string) => {
            const [r, g, b, a = 1] = css.match(/[\d.]+/g)!.map(Number)
            return a ? 0.3 * r + 0.6 * g + 0.1 * b : undefined
          }
          const at = (word: string) => {
            const w = d.createTreeWalker(d.body, NodeFilter.SHOW_TEXT)
            for (let n = w.nextNode(); n; n = w.nextNode()) {
              if (!n.nodeValue!.includes(word)) continue
              const css = (e: Element) => frame.contentWindow!.getComputedStyle(e)
              let e: Element | null = n.parentElement!
              const ink = light(css(e).color)!
              while (e && light(css(e).backgroundColor) === undefined) e = e.parentElement
              return Math.abs(ink - (e ? light(css(e).backgroundColor)! : 255)) > 90
            }
          }
          resolve(Object.fromEntries(words.map((w) => [w, at(w)])))
        }
      })
    },
    { html, words },
  )
const all = (words: string[]) => Object.fromEntries(words.map((w) => [w, true]))
const WORDS = ['Invitation', 'filled paragraph', ', automatic', 'with a fill', ' and marked', 'cell of the page', 'filled cell', ', automatic too', 'text box']

test('downloaded as a web page, its text and its notes can be read (#763)', async () => {
  const v = await serve('1F3864', {}, BODY, NOTE)
  const file = await v.downloadAs('Web page')
  // (the text box is drawn: its fill is not the background of an element)
  const words = [...WORDS.filter((w) => w !== 'text box'), 'plain note', 'filled note', ' \u21a9']
  expect(await readable(v, file.text ?? new TextDecoder().decode(file.bytes), words)).toEqual(all(words))
  expect(v.errors).toEqual([])
})

test('converted to a web page, its text can be read, on the page and on what is filled over it (#763)', async () => {
  const v = await viewer({}, { wait: false })
  for (const color of ['1F3864', 'FFF2CC']) {
    const { data } = await convert(await doc(color, BODY, NOTE), { name: 'a.docx', to: 'html' })
    expect(await readable(v, new TextDecoder().decode(data), WORDS)).toEqual(all(WORDS))
  }
})

/** Headers and footers taller than their margin (#205): the text starts below the one and ends above the other. */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import type { DrawItem, Page } from '../src/core/draw/types'
import { DocxDocument, pageSetup } from '../src/core/docx/parser'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { LEAST_TEXT, sidesOf, textArea } from '../src/core/docx/sections'
import { DEFAULT_PAGE, type Block, type DocxMeta, type SectExtra } from '../src/core/docx/types'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { parseXml } from '../src/core/xml'
import { ZipArchive } from '../src/core/zip'
import { paginate, viewSections } from '../src/react/docx/paginate'
import { bareDocx, para, wordPart } from './docx-builder'
import { testFont } from './font-builder'

const page = { ...DEFAULT_PAGE, w: 612, h: 792, mt: 72, mb: 72, header: 36, footer: 36 }

describe('the room a page has for text', () => {
  test('a header or footer moves the text only when it reaches past its margin', () => {
    expect(textArea(page, 36, 0)).toEqual({ mt: 72, mb: 72 })
    expect(textArea(page, 100, 50)).toEqual({ mt: 136, mb: 86 })
    // (none, or one with nothing in it, whatever its distance from the edge)
    expect(textArea({ ...page, header: 200, footer: 200 }, 0, 0)).toEqual({ mt: 72, mb: 72 })
  })

  test('one as tall as the page leaves a line of text on the page', () => {
    const least = LEAST_TEXT * 0.75
    expect(textArea(page, 2000, 0)).toEqual({ mt: 792 - 72 - least, mb: 72 })
    expect(textArea(page, 0, 2000)).toEqual({ mt: 72, mb: 792 - 72 - least })
    // (margins of the file that leave no room themselves stay as they are)
    expect(textArea({ ...page, mt: 500, mb: 400 }, 600, 600)).toEqual({ mt: 500, mb: 400 })
  })

  test('a negative margin in the file is an exact one, until it is changed', () => {
    const read = (top: number, bottom: number, how = {}) => pageSetup(parseXml(`<sectPr><pgMar top="${top}" bottom="${bottom}" gutter="400"/></sectPr>`), how)
    const exact = read(-1440, -1000)
    expect([exact.mt, exact.mb]).toEqual([72, 50])
    expect(textArea(exact, 300, 300)).toEqual({ mt: 72, mb: 50 })
    expect(textArea({ ...exact, mt: 80 }, 300, 0).mt).toBe(336)
    const top = sidesOf(read(-1440, 1440, { gutterAtTop: true }))
    expect(textArea(top, 300, 300)).toEqual({ mt: 92, mb: 336 })
    expect(read(1440, 1440)).not.toHaveProperty('fixedTop')
  })
})

describe('the pages of the view', () => {
  const block = (h: number, heights: WeakMap<Block, number>) => {
    const b = { t: 'p', ps: {}, runs: [] } as unknown as Block
    heights.set(b, h)
    return b
  }
  test('each page is cut by the header of its kind and section', () => {
    const heights = new WeakMap<Block, number>()
    const small = { ...page, h: 225, mt: 0, mb: 0 } // 300 px
    const brk = { t: 'sect', page: small, kind: 'nextPage', sx: { hf: {}, titlePg: true } satisfies SectExtra } as unknown as Block
    heights.set(brk, 0)
    const blocks = [...Array.from({ length: 6 }, () => block(100, heights)), brk, ...Array.from({ length: 4 }, () => block(100, heights))]
    const meta: DocxMeta = { page: small, final: true, evenOdd: true }
    const secs = viewSections(blocks, meta)
    const asked: string[] = []
    const cut = (evenOdd?: boolean) =>
      paginate(blocks, heights, blocks.length, secs[0].avail, secs[0].cols, undefined, undefined, secs, undefined, undefined, {
        evenOdd,
        of: (sec, kind) => (asked.push(`${sec} ${kind}`), kind === 'first' ? { mt: 150, mb: 0 } : kind === 'even' ? { mt: 50, mb: 25 } : { mt: 0, mb: 0 }),
      })
    // first: 100 px, even: 200 px, others 300 px
    expect(cut(true).map((p) => [p.start, p.area?.avail])).toEqual([[0, 100], [1, 200], [3, undefined], [7, 200], [9, undefined]])
    expect(asked).toEqual(['0 first', '0 even', '0 default', '1 even', '1 default'])
    expect(cut().map((p) => p.start)).toEqual([0, 1, 4, 7, 10])
  })
})

const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const lines = (n: number, t: string) => Array.from({ length: n }, (_, i) => para(`${t}${i + 1}`)).join('')

/** the first and the last line of the text of each page: what it says, and its baseline */
async function pdfLines(head: number, foot: number, margin: number, space = '') {
  const part = (id: string, tag: 'header' | 'footer', n: number) => ({
    file: wordPart(tag === 'header' ? 'hdr' : 'ftr', lines(n, tag === 'header' ? 'H' : 'F').replaceAll('<w:p>', `<w:p>${space && `<w:pPr>${space}</w:pPr>`}`)),
    rel: `<Relationship Id="${id}" Type="${R}/${tag}" Target="${id}.xml"/>`,
    ref: `<w:${tag}Reference w:type="default" r:id="${id}"/>`,
  })
  const [h, f] = [part('h1', 'header', head), part('f1', 'footer', foot)]
  const blob = await bareDocx(lines(60, 'B'), {
    rPrDefault: '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="24"/>',
    files: { 'word/h1.xml': h.file, 'word/f1.xml': f.file },
    rels: h.rel + f.rel,
    sectPr: `${h.ref}${f.ref}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="${margin}" w:right="1440" w:bottom="${margin}" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>`,
  })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const input = await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
  const pages: Page[] = await docxPages(input, { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async () => null, onWarning: () => {} })
  const texts = (items: DrawItem[]): Extract<DrawItem, { t: 'text' }>[] => items.flatMap((it) => (it.t === 'text' ? [it] : it.t === 'group' ? texts(it.items) : []))
  return pages.map((p) => {
    const body = texts(p.items).filter((t) => t.text.startsWith('B'))
    return { n: body.length, first: body[0].text, top: body[0].y, bottom: body.at(-1)!.y, height: p.h }
  })
}

describe('the PDF', () => {
  test('leaves the text where an exact margin has it', async () => {
    const [usual] = await pdfLines(1, 1, 1440)
    const [exact] = await pdfLines(10, 10, -1440)
    expect([exact.n, exact.top]).toEqual([usual.n, usual.top])
    const [tall] = await pdfLines(10, 10, 1440)
    // (ten lines of 16 px from 48 px: 208 px, 112 past the margin, at both ends)
    expect(tall.top - usual.top).toBeCloseTo(112, 1)
    expect(usual.n - tall.n).toBe(14)
  })

  test('counts the space above and below the paragraphs of a header and a footer', async () => {
    const [usual] = await pdfLines(1, 1, 1440)
    const [tall] = await pdfLines(3, 3, 1440, '<w:spacing w:before="400" w:after="400"/>')
    // (three lines of 16 px and four spaces of 20 pt, from 48 px)
    expect(tall.top - usual.top).toBeCloseTo(48 + 48 + (4 * 20 * 96) / 72 - 96, 1)
    expect(tall.bottom).toBeLessThan(tall.height - 48 - 48 - (4 * 20 * 96) / 72)
  })

  test('has the text on the page under a header as tall as the page', async () => {
    const pages = await pdfLines(90, 1, 1440)
    expect(pages).toHaveLength(60)
    for (const p of pages) expect(p.bottom).toBeLessThan(p.height)
  })
})

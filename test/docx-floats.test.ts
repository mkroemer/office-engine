/**
 * Floating objects on the library's pages (the PDF): text goes around them on the side the file says, in a table cell
 * they are placed by the cell and its text goes around them, and one placed by the page that stands over lines before
 * its anchor moves those lines too.
 */
import { describe, expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { lineRoom } from '../src/core/docx/wrap'
import type { DrawItem, Page } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para } from './docx-builder'
import { testFont } from './font-builder'

const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const TINY_PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP8z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
/** 1 inch margins on a letter page: the text is 624 px wide from 96 px; a character of 12 pt is 16 px, a line 16 px */
const PT = 12700

interface Anchor {
  w: number
  h: number
  x?: number
  vRel?: string
  wrap?: string
  side?: string
  alignRight?: boolean
}

const anchor = ({ w, h, x = 0, vRel = 'paragraph', wrap = 'wrapSquare', side = 'bothSides', alignRight }: Anchor) =>
  `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" behindDoc="0"><wp:positionH relativeFrom="column">${alignRight ? '<wp:align>right</wp:align>' : `<wp:posOffset>${x * PT}</wp:posOffset>`}</wp:positionH><wp:positionV relativeFrom="${vRel}"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="${w * PT}" cy="${h * PT}"/>${wrap === 'wrapSquare' ? `<wp:wrapSquare wrapText="${side}"/>` : `<wp:${wrap}/>`}<wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rImg"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`

async function layout(body: string): Promise<Page[]> {
  const blob = await bareDocx(body, { rPrDefault: '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="24"/>', files: { 'word/media/a.png': TINY_PNG }, rels: `<Relationship Id="rImg" Type="${R}/image" Target="media/a.png"/>`, types: '<Default Extension="png" ContentType="image/png"/>' })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  return docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null) })
}

type Text = Extract<DrawItem, { t: 'text' }>
type Image = Extract<DrawItem, { t: 'image' }>
const flat = (items: DrawItem[]): DrawItem[] => items.flatMap((i) => (i.t === 'group' ? [i, ...flat(i.items)] : [i]))
const texts = (p: Page) => flat(p.items).filter((i): i is Text => i.t === 'text')
const images = (p: Page) => flat(p.items).filter((i): i is Image => i.t === 'image')
const word = (p: Page, w: string) => texts(p).find((t) => t.text.startsWith(w))!
const words = (n: number) => 'aaa '.repeat(n).trim()
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const end = (t: Text) => t.x + t.advances.reduce((a, b) => a + b, 0)

describe('the side text goes on (wp:wrapSquare wrapText)', () => {
  // (the picture: 100 px wide, its left edge `x` pt from the column's)
  const at = (side: string, x: number) => layout(`<w:p>${anchor({ w: 75, h: 30, x, side })}${run(words(40))}</w:p>`)
  const firstX = async (side: string, x: number) => texts((await at(side, x))[0])[0].x

  test('both sides: the wider one', async () => {
    expect(await firstX('bothSides', 75)).toBeCloseTo(96 + 200, 0)
  })
  test('left only, right only', async () => {
    expect(await firstX('left', 150)).toBeCloseTo(96, 0)
    expect(await firstX('right', 150)).toBeCloseTo(96 + 300, 0)
  })
  test('left only where there is no room on the left: below', async () => {
    const [p] = await at('left', 0)
    expect(texts(p)[0].y).toBeGreaterThan(96 + 40)
  })
  test('largest: the side with more room', () => {
    const fl = { hRel: 'column', x: 0, vRel: 'paragraph', y: 0, wrap: 'square' as const, side: 'largest', dist: [0, 0, 0, 0] as [number, number, number, number] }
    expect(lineRoom([{ x: 100, y: 0, w: 100, h: 50, fl }], 0, 600, 0, 16)).toEqual({ x: 200, w: 400, top: 0 })
    expect(lineRoom([{ x: 400, y: 0, w: 100, h: 50, fl }], 0, 600, 0, 16)).toEqual({ x: 0, w: 400, top: 0 })
  })
})

describe('a float anchored in a table cell', () => {
  const cell = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
  const two = (first: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid><w:tr>${cell(first)}${cell(para('other'))}</w:tr></w:tbl>${para('after')}`

  test('"column, right" is the cell\'s right, and the text goes around it', async () => {
    const [p] = await layout(two(`<w:p>${anchor({ w: 75, h: 30, alignRight: true })}${run(words(30))}</w:p>`))
    const [image] = images(p)
    const other = word(p, 'other')
    // (in the first cell: left of where the second one's text starts)
    expect(image.x + image.w).toBeLessThan(other.x)
    expect(image.x).toBeGreaterThan(96 + 100)
    const beside = texts(p).filter((t) => t.x < image.x + image.w && t.text !== 'other' && t.y > image.y && t.y - 12 < image.y + image.h)
    expect(beside.length).toBeGreaterThan(0)
    for (const t of beside) expect(end(t)).toBeLessThanOrEqual(image.x + 1)
  })

  test('the row is as high as the picture reaches', async () => {
    const [p] = await layout(two(`<w:p>${anchor({ w: 75, h: 150, wrap: 'wrapTopAndBottom' })}${run('under')}</w:p>`))
    const [image] = images(p)
    expect(word(p, 'under').y).toBeGreaterThan(image.y + image.h)
    expect(word(p, 'after').y).toBeGreaterThan(image.y + image.h)
    const [beside] = await layout(two(`<w:p>${anchor({ w: 75, h: 150 })}${run('short')}</w:p>`))
    expect(word(beside, 'after').y).toBeGreaterThan(images(beside)[0].y + images(beside)[0].h)
  })
})

describe('a float placed by the page over lines before its anchor', () => {
  const before = Array.from({ length: 4 }, (_, i) => para(`${i} ${words(30)}`)).join('')

  test('the lines before the anchor go around it too', async () => {
    // (at the top of the margin, anchored after four paragraphs)
    const [p] = await layout(before + `<w:p>${anchor({ w: 150, h: 60, vRel: 'margin' })}${run('anchor')}</w:p>`)
    const [image] = images(p)
    expect(images(p)).toHaveLength(1)
    expect(image.y).toBeCloseTo(96, 0)
    for (const t of texts(p)) if (t.y - 12 < image.y + image.h - 1) expect(t.x).toBeGreaterThanOrEqual(image.x + image.w - 1)
    expect(texts(p)[0].x).toBeCloseTo(96 + 200, 0)
  })

  test('one that would push its own anchor off the page is left where it is', async () => {
    // (the whole page, anchored after text: with it there first, no line of the page is free)
    const pages = await layout(before + `<w:p>${anchor({ w: 468, h: 648, vRel: 'margin', wrap: 'wrapTopAndBottom' })}${run('anchor')}</w:p>`)
    expect(word(pages[0], '0 ').y).toBeLessThan(130)
    expect(pages.flatMap(images).length).toBe(1)
    expect(pages.flatMap((p) => texts(p)).some((t) => t.text.startsWith('anchor'))).toBe(true)
  })
})

describe('a float in a cell whose text cannot go around it', () => {
  const cell = (body: string) => `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${body}</w:tc>`
  const table = (first: string, trPr = '') => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid><w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cell(first)}${cell(`<w:p>${run('other')}</w:p>`)}</w:tr></w:tbl>`
  const exact = '<w:trHeight w:val="600" w:hRule="exact"/>'
  const captioned = (a: Anchor, trPr?: string) => layout(table(`<w:p>${anchor(a)}${run('caption')}</w:p>`, trPr))

  test.each([
    ['as wide as the cell', { w: 230, h: 25 }],
    ['wide and higher than the row', { w: 200, h: 60 }],
    ['with text above and below only', { w: 60, h: 30, wrap: 'wrapTopAndBottom' }],
  ] as [string, Anchor][])('a row of exact height, a picture %s: both are drawn, the text where it would be without it', async (_name, a) => {
    const [p] = await captioned(a, exact)
    expect(images(p)).toHaveLength(1)
    expect(word(p, 'caption').y).toBeCloseTo(word(p, 'other').y, 0)
  })

  test('a row of exact height draws the pictures of the paragraphs that have no line in it', async () => {
    const [p] = await layout(table(`<w:p>${run('first')}</w:p><w:p>${run('second')}</w:p><w:p>${run('third')}</w:p><w:p>${anchor({ w: 60, h: 30 })}${run('fourth')}</w:p>`, exact))
    expect(images(p)).toHaveLength(1)
    expect(texts(p).some((t) => t.text.startsWith('fourth'))).toBe(false)
  })

  test('a picture higher than a page takes no text off it', async () => {
    const [p] = await captioned({ w: 230, h: 900 })
    expect(images(p)).toHaveLength(1)
    expect(word(p, 'caption').y).toBeLessThan(p.h)
  })
})

describe('tables in tables, in rows of exact height', () => {
  const tbl = (body: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="300" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr>${body}</w:tc></w:tr></w:tbl>`
  const nested = (depth: number, own: string): string => (depth ? tbl(`${nested(depth - 1, own)}<w:p>${own}${run('aaa')}</w:p>`) : `<w:p>${run('aaa')}</w:p>`)
  const taken = async (depth: number, own: string) => {
    const body = nested(depth, own).repeat(5)
    let least = Infinity
    for (let i = 0; i < 3; i++) {
      const start = performance.now()
      await layout(body)
      least = Math.min(least, performance.now() - start)
    }
    return least
  }

  // (laid out twice at every level, twice as deep would take 64 times as long)
  test.each([
    ['', ''],
    [' with a float in every cell', anchor({ w: 60, h: 30 })],
  ])('take no longer by the doubling of each level%s', async (_name, own) => {
    // (warmed up first: the first layouts of a process are slow whatever their depth)
    await taken(8, own)
    const shallow = Math.max(await taken(6, own), 2)
    expect((await taken(12, own)) / shallow).toBeLessThan(16)
  })
})

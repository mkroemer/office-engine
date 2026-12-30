/** The text a reader gets from a PDF of right-to-left words whose font draws several letters as one glyph (#648, #211) */
import { describe, expect, test } from 'bun:test'
import { layoutParagraphs } from '../src/core/draw/text'
import { FontBook } from '../src/core/font/book'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from './docx-builder'
import { writePdf } from '../src/core/pdf/writer'
import type { DrawItem } from '../src/core/draw/types'
import { buildFont, layoutTable, ligatureSubst, singleSubst } from './font-tables'

/** space, alef, seen, lam, meem, the madda above, heh */
const CHARS = [0x20, 0x627, 0x633, 0x644, 0x645, 0x647, 0x653]
const GLYPH = (cp: number) => CHARS.indexOf(cp) + 1
/** lam-alef, lam-lam-heh and an alef with its madda composed, as fonts have them */
const LAM_ALEF = CHARS.length + 1
const LIGATURES: [number[], number][] = [
  [[GLYPH(0x644), GLYPH(0x627)], LAM_ALEF],
  [[GLYPH(0x644), GLYPH(0x644), GLYPH(0x647)], LAM_ALEF + 1],
  [[GLYPH(0x627), GLYPH(0x653)], LAM_ALEF + 2],
]
const font = (cff: boolean, chars = CHARS) =>
  buildFont({
    advances: [500, ...CHARS.map(() => 500), 800, 900, 500],
    chars: chars.map((c) => [c, GLYPH(c)] as [number, number]),
    gsub: layoutTable(false, [['rlig', [0]]], [{ type: 4, subtables: [ligatureSubst(LIGATURES)] }], ['arab']),
    cff,
  })

const WORDS = ['لا', 'سلام', 'الله', 'اٗس'.replace('ٗ', 'ٓ'), 'سلا ملا لا', 'لالا']

async function read(src: ReturnType<typeof font>, WORDS: string[]) {
  const book = new FontBook([{ family: 'A', src }])
  const style = { font: 'A', size: 20, color: { r: 0, g: 0, b: 0, a: 1 } }
  const paras = WORDS.map((text) => ({ runs: [{ text, style }], align: 'right' as const, rtl: true, marL: 0, indent: 0, lineMult: 1.5, before: 0, after: 0, emptySize: 20 }))
  const { items } = await layoutParagraphs(book, paras, 300, {})
  const drawn = items.flatMap((i) => (i.t === 'text' ? [i.glyphs.length] : []))
  const bytes = await writePdf([{ w: 300, h: 300, items }])
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs')
  const doc = await pdfjs.getDocument({ data: bytes.slice(), useSystemFonts: false, isEvalSupported: false }).promise
  const page = await doc.getPage(1)
  const content = await page.getTextContent()
  const text = content.items.map((i) => ('str' in i ? i.str + (i.hasEOL ? '\n' : '') : '')).join('')
  const list = await page.getOperatorList()
  /** the glyphs the file draws, by what the reader takes each for */
  const shown = list.fnArray.flatMap((fn, i) => (fn === pdfjs.OPS.showText ? (list.argsArray[i][0] as unknown[]).filter((g) => typeof g === 'object' && g) : [])) as { unicode: string }[]
  return { text, drawn, shown: shown.length }
}

describe('a ligature in right-to-left text of a PDF', () => {
  for (const cff of [false, true])
    test(`is read back in the order of its letters (${cff ? 'PostScript' : 'TrueType'} outlines)`, async () => {
      const { text, drawn } = await read(font(cff), WORDS)
      // (the ligatures are what is drawn: a word of fewer glyphs than letters)
      expect(drawn[0]).toBe(1)
      expect(text.trim().split('\n')).toEqual(WORDS)
    })

  test('a font without a space has no blank glyph to put beside it: nothing else is drawn', async () => {
    const { text, drawn, shown } = await read(font(false, CHARS.slice(1)), ['سلام'])
    expect([drawn, shown]).toEqual([[3], 3])
    expect((await read(font(false), ['سلام'])).shown).toBe(4)
    expect([...text.trim()].sort()).toEqual([...'سلام'].sort())
  })
})

test('a justified right-to-left line with no space to stretch stands at the right', async () => {
  const book = new FontBook([{ family: 'A', src: font(false) }])
  const style = { font: 'A', size: 20, color: { r: 0, g: 0, b: 0, a: 1 } }
  // letters 10 px wide: a word of seven, one of ten that does not go beside it, one of two
  const para = { runs: [{ text: `${'س'.repeat(7)} ${'س'.repeat(10)} سس`, style }], align: 'justify' as const, rtl: true, marL: 0, indent: 0, lineMult: 1.5, before: 0, after: 0, emptySize: 20 }
  const { items } = await layoutParagraphs(book, [para], 150, {})
  const ends = items.flatMap((i) => (i.t === 'text' ? [{ y: i.y, end: i.x + i.advances.reduce((a, b) => a + b, 0) }] : []))
  const lines = [...new Set(ends.map((e) => e.y))].map((y) => Math.max(...ends.filter((e) => e.y === y).map((e) => e.end)))
  expect(lines).toEqual([150, 150])
})

describe('letters of one word in two runs', () => {
  /** beh and its final, medial and initial forms */
  const joining = () =>
    buildFont({
      advances: [500, 250, 500, 400, 300, 200],
      chars: [[0x20, 1], [0x628, 2]],
      gsub: layoutTable(false, [['fina', [0]], ['init', [2]], ['medi', [1]]], [
        { type: 1, subtables: [singleSubst([[2, 3]])] },
        { type: 1, subtables: [singleSubst([[2, 4]])] },
        { type: 1, subtables: [singleSubst([[2, 5]])] },
      ], ['arab']),
    })
  const FINA = 3
  const MEDI = 4
  const INIT = 5
  /** the glyphs from the left: the last letter first */
  const glyphs = (items: DrawItem[]) => items.flatMap((i) => (i.t === 'text' ? [{ x: i.x, g: i.glyphs }] : [])).sort((a, b) => a.x - b.x).flatMap((i) => i.g)

  test('join across them in the PDF of a sheet or a slide, not across a line break', async () => {
    const book = new FontBook([{ family: 'A', src: joining() }])
    const style = { font: 'A', size: 20, color: { r: 0, g: 0, b: 0, a: 1 } }
    const para = (runs: { text: string; br?: boolean }[]) => ({ runs: runs.map((r, k) => ({ ...r, style: { ...style, color: { ...style.color, r: k } } })), align: 'right' as const, rtl: true, marL: 0, indent: 0, lineMult: 1.5, before: 0, after: 0, emptySize: 20 })
    expect(glyphs((await layoutParagraphs(book, [para([{ text: 'بب' }, { text: 'بب' }])], 200, {})).items)).toEqual([FINA, MEDI, MEDI, INIT])
    const broken = (await layoutParagraphs(book, [para([{ text: 'بب' }, { text: '', br: true }, { text: 'بب' }])], 200, {})).items
    expect(broken.flatMap((i) => (i.t === 'text' ? i.glyphs : [])).sort()).toEqual([FINA, FINA, INIT, INIT])
  })

  test('join across them in the PDF of a document, not across a tab', async () => {
    const run = (t: string, rPr = '') => `<w:r><w:rPr><w:rtl/><w:rFonts w:ascii="A" w:hAnsi="A" w:cs="A"/>${rPr}</w:rPr>${t}</w:r>`
    const text = (t: string) => `<w:t>${t}</w:t>`
    const draw = async (body: string) => {
      const blob = await bareDocx(`<w:p><w:pPr><w:bidi/></w:pPr>${body}</w:p>`)
      const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
      const input = await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
      const [page] = await docxPages(input, { fonts: new FontBook([{ family: 'A', src: joining() }]), part: async () => null })
      return glyphs(page.items)
    }
    expect(await draw(run(text('بب')) + run(text('بب'), '<w:color w:val="FF0000"/>'))).toEqual([FINA, MEDI, MEDI, INIT])
    expect(await draw(run(text('بب')) + run('<w:tab/>') + run(text('بب'), '<w:color w:val="FF0000"/>'))).toEqual([FINA, INIT, FINA, INIT])
  })
})

/**
 * Kerning and ligatures of a document's text: none, as Word sets it, unless the run asks (w:kern, from a size on;
 * w14:ligatures), and then in the PDF from the font's own pairs (GPOS) and ligatures (GSUB).
 */
import { describe, expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { fontFeatures } from '../src/core/docx/charlook'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { writePdf } from '../src/core/pdf/writer'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, type DocxParts } from './docx-builder'
import { buildFont, layoutTable, ligatureSubst, pairPos } from './font-tables'

const CHARS = Array.from({ length: 95 }, (_, i) => 0x20 + i)
const g = (ch: string) => ch.charCodeAt(0) - 0x1f
const FI = CHARS.length + 1
/** every letter half an em, "fi" as one glyph 0.6 em, A before V 0.2 em closer */
const FONT = buildFont({
  family: 'Pairs',
  advances: [500, ...CHARS.map(() => 500), 600],
  chars: CHARS.map((c, i) => [c, i + 1]),
  gsub: layoutTable(false, [['liga', [0]]], [{ type: 4, subtables: [ligatureSubst([[[g('f'), g('i')], FI]])] }]),
  gpos: layoutTable(true, [['kern', [0]]], [{ type: 2, subtables: [pairPos([[g('A'), g('V'), -200]])] }]),
})

const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
const lig = (val: string) => `<w14:ligatures ${W14} w14:val="${val}"/>`
const run = (rPr: string) => `<w:p><w:r><w:rPr>${rPr}</w:rPr><w:t>AVfi</w:t></w:r></w:p>`

async function drawn(rPr: string, parts: DocxParts = {}) {
  // 10 pt: a letter 6.667 px
  const blob = await bareDocx(run(rPr), { rPrDefault: '<w:rFonts w:ascii="Pairs" w:hAnsi="Pairs"/><w:sz w:val="20"/>', ...parts })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const pages = await docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Pairs', src: FONT }]), part: async () => null })
  type Text = Extract<DrawItem, { t: 'text' }>
  const texts = (items: DrawItem[]): Text[] => items.flatMap((i) => (i.t === 'text' ? [i] : i.t === 'group' ? texts(i.items) : []))
  const t = texts(pages[0].items)
  expect(t.map((x) => x.text).join('')).toBe('AVfi')
  return { pages, glyphs: t.flatMap((x) => x.glyphs), width: t.flatMap((x) => x.advances).reduce((a, b) => a + b, 0) }
}

const EM = 10 * (96 / 72)

describe('w:kern and w14:ligatures', () => {
  test('a run that asks for neither is set letter by letter', async () => {
    const r = await drawn('')
    expect(r.glyphs).toEqual([g('A'), g('V'), g('f'), g('i')])
    expect(r.width).toBeCloseTo(2 * EM, 3)
  })

  test('pairs are kerned from the size w:kern says, in half points', async () => {
    expect((await drawn('<w:kern w:val="20"/>')).width).toBeCloseTo(1.8 * EM, 3)
    expect((await drawn('<w:kern w:val="21"/>')).width).toBeCloseTo(2 * EM, 3)
  })

  test('the document asks for all its text, and a run can say no', async () => {
    const parts = { rPrDefault: `<w:rFonts w:ascii="Pairs" w:hAnsi="Pairs"/><w:kern w:val="2"/><w:sz w:val="20"/>${lig('standardContextual')}` }
    const all = await drawn('', parts)
    expect(all.glyphs).toEqual([g('A'), g('V'), FI])
    expect(all.width).toBeCloseTo(1.4 * EM, 3)
    const none = await drawn(`<w:kern w:val="0"/>${lig('none')}`, parts)
    expect(none.glyphs).toEqual([g('A'), g('V'), g('f'), g('i')])
    expect(none.width).toBeCloseTo(2 * EM, 3)
  })

  test('the standard ligatures are those of every value that says "standard", or "all"', async () => {
    for (const v of ['standard', 'standardContextual', 'standardContextualHistoricalDiscretional', 'all']) expect((await drawn(lig(v))).glyphs).toHaveLength(3)
    for (const v of ['none', 'contextual', 'historicalDiscretional']) expect((await drawn(lig(v))).glyphs).toHaveLength(4)
  })

  test('the text of a ligature stays its letters in the PDF file', async () => {
    const { pages } = await drawn(lig('standard'))
    const pdf = await writePdf(pages)
    const streams: string[] = []
    const all = Buffer.from(pdf).toString('latin1')
    for (let at = all.indexOf('stream\n'); at >= 0; at = all.indexOf('stream\n', at + 7)) {
      const end = all.indexOf('\nendstream', at)
      if (end < 0) break
      const bytes = pdf.slice(at + 7, end)
      streams.push(await new Response(new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate'))).text().catch(() => ''))
      at = end
    }
    // (the ToUnicode map: the ligature's glyph stands for "f" and "i")
    expect(streams.join('\n')).toMatch(/<[0-9A-F]{4}> <00660069>/i)
  })

  test('one rule says both', () => {
    expect(fontFeatures({}, 11)).toEqual({ kerning: false, ligatures: false })
    expect(fontFeatures({ kern: 14, lig: true }, 14)).toEqual({ kerning: true, ligatures: true })
    expect(fontFeatures({ kern: 14 }, 13.5).kerning).toBe(false)
  })
})

describe('scripts whose ligatures are how they are written', () => {
  // (lam, lam, heh as one glyph in `liga`, as some fonts set a word of Arabic)
  const ARABIC = [0x644, 0x647]
  const font = buildFont({
    family: 'Joined',
    advances: [500, 500, 500, 700],
    chars: ARABIC.map((c, i) => [c, i + 1]),
    gsub: layoutTable(false, [['liga', [0]]], [{ type: 4, subtables: [ligatureSubst([[[1, 1, 2], 3]])] }], ['DFLT', 'arab']),
  })

  test('keep the ligatures of their fonts though the run asks for none', async () => {
    const blob = await bareDocx('<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t>\u0644\u0644\u0647</w:t></w:r></w:p>', { rPrDefault: '<w:rFonts w:ascii="Joined" w:hAnsi="Joined" w:cs="Joined"/><w:sz w:val="20"/><w:szCs w:val="20"/>' })
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
    const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
    const pages = await docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Joined', src: font }]), part: async () => null })
    type Text = Extract<DrawItem, { t: 'text' }>
    const texts = (items: DrawItem[]): Text[] => items.flatMap((i) => (i.t === 'text' ? [i] : i.t === 'group' ? texts(i.items) : []))
    expect(texts(pages[0].items).flatMap((t) => t.glyphs)).toEqual([3])
  })

  test('by the one rule', () => {
    for (const text of ['\u0627\u0644\u0644\u0647', '\u0720', '\u07ca', '\u0915\u094d\u0937', '\u1780\u17d2\u1798', '\u1000']) expect(fontFeatures({}, 11, text).ligatures).toBe(true)
    for (const text of ['office', 'ffi \u03b1 \u0436', '\u05d0\u05dc', '\u4e2d', '1, 2.']) expect(fontFeatures({}, 11, text).ligatures).toBe(false)
  })
})

/**
 * The pages on screen have the lines of the PDF's pages: the same words on each line, the same lines on each page.
 * Both set the text from one font file, which is made here: letters of many widths, a line gap (a line is not the
 * 1.17 em of no font in particular), kerning pairs and an "fi" ligature, which no text of a document gets by itself.
 */
import { describe, expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem, Page } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from '../test/docx-builder'
import { buildFont, layoutTable, ligatureSubst, pairPos } from '../test/font-tables'
import { useBrowser, viewer, type Viewer } from './harness'

// (headless Chromium on Linux hints fonts, which sets each glyph on a whole pixel: the PDF does not)
useBrowser({ args: ['--font-render-hinting=none'] })

const CODES = Array.from({ length: 95 }, (_, i) => 0x20 + i)
const g = (ch: string) => ch.charCodeAt(0) - 0x1f
const FI = CODES.length + 1
const PAIRS = 'av ve er re te th he en nt ar ra or ro to on ta at co ol la al li ne we wa yo ou ot ty ee es st se de ed an na in ng ve e. ,  .'.split(' ').filter((p) => p.length === 2)
const FONT = buildFont({
  family: 'Line Test',
  advances: [500, ...CODES.map((c) => (c === 32 ? 250 : 380 + ((c * 67) % 290))), 520],
  chars: CODES.map((c, i) => [c, i + 1]),
  hhea: [930, -240, 90],
  win: [930, 240],
  typo: [930, -240, 90],
  gsub: layoutTable(false, [['liga', [0]]], [{ type: 4, subtables: [ligatureSubst([[[g('f'), g('i')], FI]])] }]),
  gpos: layoutTable(true, [['kern', [0]]], [{ type: 2, subtables: [pairPos(PAIRS.map((p) => [g(p[0]), g(p[1]), -90]))] }]),
})

/** letters of East Asia, in a font of higher lines than the Latin one */
const HAN = [0x4e00, 0x4e8c, 0x4e09, 0x56db, 0x4e94]
const EAST = buildFont({ family: 'East Test', advances: [500, 250, ...HAN.map(() => 1000)], chars: [[32, 1], ...HAN.map((c, i): [number, number] => [c, i + 2])], hhea: [1100, -350, 200], win: [1100, 350], typo: [1100, -350, 200] })
const FONTS: Record<string, Uint8Array<ArrayBuffer>> = { 'Line Test': FONT, 'East Test': EAST }

const WORDS = 'the of a water average treaty voyage office file final define report answer latter yellow tone area early later count total note list page line same as the PDF has it on every sheet we were at rest'.split(' ')
let seed = 7
const random = (n: number) => (seed = (seed * 48271) % 2147483647) % n
const sentence = (words: number) => Array.from({ length: words }, () => WORDS[random(WORDS.length)]).join(' ')

const run = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`
const para = (runs: string, pPr = '') => `<w:p><w:pPr><w:spacing w:after="80"${pPr}/></w:pPr>${runs}</w:p>`
const sz = (pt: number) => `<w:sz w:val="${pt * 2}"/>`

const ASKED = '<w:kern w:val="20"/><w14:ligatures xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:val="standard"/>'

const BODY = Array.from({ length: 48 }, (_, i) => {
  const text = `${i + 1}. ${sentence(12 + random(50))}`
  switch (i % 7) {
    case 1: return para(run(text, sz(8)))
    case 2: return para(run(text), ' w:line="259" w:lineRule="auto"')
    case 3: return para(run(`${text} `) + run(sentence(4), sz(18)) + run(` ${sentence(20)}`), ' w:line="260" w:lineRule="atLeast"')
    case 4: return para(run(text, sz(9)), ' w:line="360" w:lineRule="auto"')
    // (kerned from 10 pt on, with ligatures: the text of 11 pt is, the 8 pt in it is not)
    case 5: return para(run(`${text} `, ASKED) + run(sentence(8), ASKED + sz(8)) + run(` office ${sentence(6)}`, ASKED))
    default: return para(run(text))
  }
}).join('')

const docx = () => bareDocx(`${BODY}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>`, {
  rPrDefault: `<w:rFonts w:ascii="Line Test" w:hAnsi="Line Test" w:cs="Line Test"/>${sz(11)}`,
})

/** the lines of each page of the PDF, their words */
async function printed(blob: Blob): Promise<string[][]> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const pages: Page[] = await docxPages(await readDocx(doc), { fonts: new FontBook(Object.entries(FONTS).map(([family, src]) => ({ family, src }))), part: async () => null })
  type Text = Extract<DrawItem, { t: 'text' }>
  const texts = (items: DrawItem[]): Text[] => items.flatMap((i) => (i.t === 'text' ? [i] : i.t === 'group' ? texts(i.items) : []))
  return pages.map((p) => {
    const lines = new Map<number, Text[]>()
    for (const t of texts(p.items)) {
      const y = Math.round(t.y * 10)
      lines.set(y, [...(lines.get(y) ?? []), t])
    }
    return [...lines].sort((a, b) => a[0] - b[0]).map(([, ts]) => ts.sort((a, b) => a.x - b.x).map((t) => t.text).join('').trim())
  })
}

/** the lines of each page on screen, their words */
const shown = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll('.de-pages .de-page-inner')].map((page) => {
      const lines: string[] = []
      const range = document.createRange()
      for (const p of page.querySelectorAll('[data-pa]')) {
        let bottom = -Infinity
        const walk = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
        for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null) {
          for (let i = 0; i < n.length; i++) {
            range.setStart(n, i)
            range.setEnd(n, i + 1)
            const r = range.getClientRects()[0]
            if (!r) continue
            // (a new line begins below the middle of the one before; larger text of a line reaches higher and lower)
            if (r.top + r.height / 2 > bottom) lines.push('')
            bottom = Math.max(r.top + r.height / 2 > bottom ? -Infinity : bottom, r.bottom)
            lines[lines.length - 1] += n.data[i]
          }
        }
      }
      return lines.map((l) => l.trim())
    }),
  )

describe('a document on screen and in its PDF', () => {
  test('has the same lines on the same pages', async () => {
    const blob = await docx()
    const bytes = Buffer.from(await blob.arrayBuffer())
    const pdf = await printed(blob)
    expect(pdf.length).toBeGreaterThan(2)
    const v = await viewer(
      { src: 'gen/lines.docx', editable: true, fonts: JSON.stringify([{ family: 'Line Test', src: 'gen/line.ttf' }]) },
      {
        viewport: { width: 1200, height: 9000 },
        setup: (v) => v.ctx.route('**/gen/**', (route) => route.fulfill({ body: route.request().url().endsWith('.ttf') ? Buffer.from(FONT) : bytes, contentType: 'application/octet-stream' })),
      },
    )
    await v.page.waitForFunction((n) => document.querySelectorAll('.de-pages .de-page-inner').length >= n, pdf.length)
    await v.page.waitForTimeout(300)
    expect(await shown(v)).toEqual(pdf)
    // the letters of a ligature are still each a place of the caret
    const at = () => v.page.evaluate(() => `${getSelection()!.anchorOffset}`)
    await v.page.evaluate(() => {
      const run = [...document.querySelectorAll('.de-pages [data-pa="5"] span[data-o]')].pop()!.firstChild as Text
      ;(run.parentElement!.closest('[contenteditable=true]') as HTMLElement).focus()
      getSelection()!.collapse(run, run.data.indexOf('office') + 1)
    })
    const from = Number(await at())
    for (let i = 1; i <= 4; i++) {
      await v.page.keyboard.press('ArrowRight')
      expect(Number(await at())).toBe(from + i)
    }
    expect(v.errors).toEqual([])
  })

  test('a run of Latin and East Asian letters has lines as high as each font makes them', async () => {
    const han = () => Array.from({ length: 2 + random(3) }, () => String.fromCodePoint(HAN[random(HAN.length)])).join('')
    const body = Array.from({ length: 60 }, (_, i) => para(run(`${i + 1}. ${Array.from({ length: 30 }, (_, k) => (k % 9 === 4 ? han() : WORDS[random(WORDS.length)])).join(' ')}`))).join('')
    const blob = await bareDocx(body, { rPrDefault: `<w:rFonts w:ascii="Line Test" w:hAnsi="Line Test" w:eastAsia="East Test" w:cs="Line Test"/>${sz(11)}` })
    const bytes = Buffer.from(await blob.arrayBuffer())
    const pdf = await printed(blob)
    const v = await viewer(
      { src: 'gen/mixed.docx', fonts: JSON.stringify(Object.keys(FONTS).map((family) => ({ family, src: `gen/${family.split(' ')[0]}.ttf` }))) },
      {
        viewport: { width: 1200, height: 9000 },
        setup: (v) => v.ctx.route('**/gen/**', (route) => route.fulfill({ body: route.request().url().endsWith('.ttf') ? Buffer.from(route.request().url().endsWith('East.ttf') ? EAST : FONT) : bytes, contentType: 'application/octet-stream' })),
      },
    )
    await v.page.waitForFunction((n) => document.querySelectorAll('.de-pages .de-page-inner').length >= n, pdf.length)
    await v.page.waitForTimeout(500)
    expect(await shown(v)).toEqual(pdf)
    expect(v.errors).toEqual([])
  })

  test('text of Arabic keeps the ligatures of its font, Latin text beside it has none', async () => {
    const blob = await bareDocx(para(run('office ') + run('\u0627\u0644\u0644\u0647', '<w:rtl/>')))
    const bytes = Buffer.from(await blob.arrayBuffer())
    const v = await viewer({ src: 'gen/arabic.docx' }, { setup: (v) => v.ctx.route('**/gen/**', (route) => route.fulfill({ body: bytes, contentType: 'application/octet-stream' })) })
    await v.page.locator('.de-pages [data-pa]').first().waitFor()
    const ligatures = await v.page.locator('.de-pages [data-pa] span[data-o]').evaluateAll((spans) => spans.map((s) => getComputedStyle(s).fontVariantLigatures))
    expect(ligatures).toEqual(['no-common-ligatures', 'common-ligatures'])
    expect(v.errors).toEqual([])
  })

  test('a list item of an exact line height is that high, whatever the size of its number', async () => {
    const item = `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:spacing w:line="240" w:lineRule="exact"/></w:pPr>${run('item', sz(11))}</w:p>`
    const numbering = {
      'word/numbering.xml': `<?xml version="1.0"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr><w:rPr>${sz(20)}</w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
    }
    const blob = await bareDocx(item + item, {
      rPrDefault: `<w:rFonts w:ascii="Line Test" w:hAnsi="Line Test" w:cs="Line Test"/>${sz(11)}`,
      files: numbering,
      rels: '<Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>',
      types: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
    })
    const bytes = Buffer.from(await blob.arrayBuffer())
    const v = await viewer(
      { src: 'gen/list.docx', fonts: JSON.stringify([{ family: 'Line Test', src: 'gen/line.ttf' }]) },
      { setup: (v) => v.ctx.route('**/gen/**', (route) => route.fulfill({ body: route.request().url().endsWith('.ttf') ? Buffer.from(FONT) : bytes, contentType: 'application/octet-stream' })) },
    )
    await v.page.locator('.de-pages .de-marker').first().waitFor()
    const heights = await v.page.locator('.de-pages [data-pa]').evaluateAll((ps) => ps.map((p) => p.getBoundingClientRect().height))
    // (as with no number larger than the line: the line's 16 px and what the number's box adds below them)
    expect(heights).toEqual([20, 20])
    expect(v.errors).toEqual([])
  })
})

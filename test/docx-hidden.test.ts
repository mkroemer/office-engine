/**
 * A paragraph whose mark and runs are all hidden is not there (#779): no line, space or number in the PDF, and a table
 * row with nothing else is not there either. The file keeps it.
 */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import { DocxDocument } from '../src/core/docx/parser'
import { docxPages, readDocx } from '../src/core/docx/layout'
import type { DrawItem, Page } from '../src/core/draw/types'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { paraSpec } from '../src/core/docx/spec'
import { Engine } from '../src/core/worker/engine'
import { docxToHtml, docxToMarkdown, docxToText } from '../src/react/file/text'
import { bareDocx, listParts, para, wordPart, type DocxParts } from './docx-builder'
import { testFont } from './font-builder'

const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const RPR = '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="24"/>'

/** a paragraph hidden whole (`mark`, `run`: which of the two is) */
const hidden = (text: string, pPr = '', o: { mark?: boolean; run?: boolean } = {}) =>
  `<w:p><w:pPr>${pPr}<w:rPr>${o.mark === false ? '' : '<w:vanish/>'}</w:rPr></w:pPr><w:r><w:rPr>${o.run === false ? '' : '<w:vanish/>'}</w:rPr><w:t>${text}</w:t></w:r></w:p>`
const cell = (body: string, tcPr = '') => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${tcPr}</w:tcPr>${body}</w:tc>`
const tbl = (...rows: string[][]) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${rows[0].map(() => '<w:gridCol w:w="4000"/>').join('')}</w:tblGrid>${rows.map((r) => `<w:tr>${r.join('')}</w:tr>`).join('')}</w:tbl>`

async function open(body: string, parts: DocxParts = {}) {
  const blob = await bareDocx(body, { rPrDefault: RPR, ...parts })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  return { pkg, input: await readDocx(doc) }
}

async function layout(body: string, parts: DocxParts = {}): Promise<Page[]> {
  const { input } = await open(body, parts)
  return docxPages(input, { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async () => null })
}

/** each line of text of a page as [its baseline from the first line's, its text] */
function lines(page: Page): [number, string][] {
  const found: { y: number; x: number; text: string }[] = []
  const walk = (items: DrawItem[]) => items.forEach((it) => (it.t === 'group' ? walk(it.items) : it.t === 'text' ? found.push(it) : undefined))
  walk(page.items)
  found.sort((a, b) => a.y - b.y || a.x - b.x)
  const out: [number, string][] = []
  for (const t of found) {
    const y = Math.round(t.y - found[0].y)
    if (out.length && out[out.length - 1][0] === y) out[out.length - 1][1] += t.text
    else out.push([y, t.text])
  }
  return out
}

const paragraphs = (blocks: Block[]) => blocks.filter((b): b is Paragraph => b.t === 'p')
/** the paragraphs of a body read, by what is shown of them and whether they are gone */
const read = async (body: string, parts: DocxParts = {}) => paragraphs((await open(body, parts)).input.blocks).map((p) => !!p.gone)

describe('a paragraph hidden whole', () => {
  const after = '<w:spacing w:after="200"/>'
  const sheet = (each: string) => para('Question 1', after) + each.repeat(8) + para('Question 2', after)

  test('takes no line and no space in the PDF', async () => {
    const [page] = await layout(sheet(hidden('Hidden', after)))
    const [plain] = await layout(sheet(''))
    expect(lines(page)).toEqual(lines(plain))
  })

  test('hidden by its style, or with no run at all, the same', async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="Gone"><w:name w:val="Gone"/><w:rPr><w:vanish/></w:rPr></w:style>'
    const styled = '<w:p><w:pPr><w:pStyle w:val="Gone"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>'
    const empty = '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr></w:p>'
    expect(await read(para('a') + styled + empty + para('b'), { styles })).toEqual([false, true, true, false])
  })

  test('the mark alone hidden, or the runs alone: the paragraph is there', async () => {
    expect(await read(hidden('shown', '', { run: false }) + hidden('x', '', { mark: false }) + para('end'))).toEqual([false, false, false])
    const [page] = await layout(para('a') + hidden('x', '', { mark: false }) + para('b'))
    expect(lines(page)).toEqual([[0, 'a'], [32, 'b']])
  })

  test('a page break, one before the paragraph, or a picture that shows keeps it', async () => {
    const brk = '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>'
    expect(await read(para('a') + brk + para('b'))).not.toContain(true)
    expect(await read(para('a') + hidden('x', '<w:pageBreakBefore/>') + para('b'))).toEqual([false, false, false])
  })

  test('takes no number: the list counts on past it', async () => {
    const numbering = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>')
    const num = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
    const { input } = await open(para('a', num) + hidden('b', num) + para('c', num), numbering)
    expect(paragraphs(input.blocks).map((p) => p.marker?.text.trim())).toEqual(['1.', undefined, '2.'])
    // (one of which only the mark is hidden is shown, and counts)
    const shown = await open(para('a', num) + hidden('b', num, { run: false }) + para('c', num), numbering)
    expect(paragraphs(shown.input.blocks).map((p) => p.marker?.text.trim())).toEqual(['1.', '2.', '3.'])
  })

  test('a row with nothing else is not there; a row with more stays', async () => {
    const [page] = await layout(tbl([cell(para('r1')), cell(para('s1'))], [cell(hidden('r2')), cell(hidden('s2') + hidden('t2'))], [cell(hidden('r3')), cell(para('s3'))]) + para('end'))
    const [plain] = await layout(tbl([cell(para('r1')), cell(para('s1'))], [cell('<w:p/>'), cell(para('s3'))]) + para('end'))
    expect(lines(page)).toEqual(lines(plain))
  })

  test('a row of a vertically merged cell stays', async () => {
    const [page] = await layout(tbl([cell(hidden('a'), '<w:vMerge w:val="restart"/>'), cell(hidden('b'))], [cell('<w:p/>', '<w:vMerge/>'), cell(hidden('c'))]) + para('end'))
    expect(lines(page)[0][1]).toBe('end')
    expect(lines(page)[0][0]).toBe(0)
    const [bare] = await layout(para('end'))
    const y = (p: Page) => (p.items.find((i) => i.t === 'text') as Extract<DrawItem, { t: 'text' }>).y
    expect(y(page)).toBeGreaterThan(y(bare))
  })

  test('a table of hidden rows only, and a header of hidden text, take nothing', async () => {
    const [page] = await layout(para('a') + tbl([cell(hidden('x'))]) + para('b'))
    expect(lines(page)).toEqual([[0, 'a'], [16, 'b']])
  })

  test('a bookmark in it goes to what comes next', async () => {
    const ref = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGEREF here </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>9</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
    const target = '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:bookmarkStart w:id="1" w:name="here"/><w:r><w:rPr><w:vanish/></w:rPr><w:t>x</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>'
    const pages = await layout(ref + target + '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>there</w:t></w:r></w:p>')
    expect(lines(pages[0])[0][1]).toBe('2')
  })
})

describe('a table of the file', () => {
  test('keeps its rows in the model', async () => {
    const { input } = await open(tbl([cell(para('r1'))], [cell(hidden('r2'))]))
    expect((input.blocks[0] as Table).rows.length).toBe(2)
  })
})

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

describe('a paragraph hidden whole, in what else is made of the document', () => {
  const body = para('one') + hidden('secret') + tbl([cell(para('kept'))], [cell(hidden('row'))], [cell(para('last'))]) + hidden('again') + para('two')
  const plain = para('one') + tbl([cell(para('kept'))], [cell(para('last'))]) + para('two')

  test('is not in the text, the Markdown or the web page', async () => {
    const [a, b] = [(await open(body)).input.blocks, (await open(plain)).input.blocks]
    expect(docxToText(a)).toBe(docxToText(b))
    expect(docxToMarkdown(a)).toBe(docxToMarkdown(b))
    expect(docxToHtml(a)).toBe(docxToHtml(b))
  })

  test('is not the heading a header shows, and a note it refers to is not numbered', async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>'
    const h1 = '<w:pStyle w:val="Heading1"/>'
    const field = '<w:p><w:fldSimple w:instr=" STYLEREF &quot;heading 1&quot; \\l "><w:r><w:t>stored</w:t></w:r></w:fldSimple></w:p>'
    const ref = (id: number, vanish = '') => `<w:r><w:rPr>${vanish}</w:rPr><w:footnoteReference w:id="${id}"/></w:r>`
    const note = (id: number) => `<w:footnote w:id="${id}"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> note${id}</w:t></w:r></w:p></w:footnote>`
    const secret = `<w:p><w:pPr>${h1}<w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>Secret</w:t></w:r>${ref(1, '<w:vanish/>')}</w:p>`
    const pages = await layout(para('Shown', h1) + secret + `<w:p><w:r><w:t>text</w:t></w:r>${ref(2)}</w:p>`, {
      styles,
      files: { 'word/header1.xml': wordPart('hdr', field), 'word/footnotes.xml': wordPart('footnotes', note(1) + note(2)) },
      rels: `<Relationship Id="rH" Type="${R}/header" Target="header1.xml"/><Relationship Id="rN" Type="${R}/footnotes" Target="footnotes.xml"/>`,
      sectPr: '<w:headerReference w:type="default" r:id="rH"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>',
    })
    const text = lines(pages[0]).map((l) => l[1])

    // (the header's, the heading, the one note: numbered 1, on its line and at the foot)
    expect(text).toEqual(['Shown', 'Shown', '1', 'text', '1', ' note2'])
  })
})

describe('a paragraph hidden whole, with what else it may hold', () => {
  const pr = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'

  test('a section break in it still ends the section', async () => {
    const pages = await layout(para('one') + hidden('x', `<w:sectPr>${pr}</w:sectPr>`) + para('two'))
    expect(pages.map((p) => lines(p).map((l) => l[1]))).toEqual([['one'], ['two']])
  })

  test('the ends of a table of contents in it: the entries are there', async () => {
    const chr = (type: string) => `<w:r><w:rPr><w:vanish/></w:rPr><w:fldChar w:fldCharType="${type}"/></w:r>`
    const gone = (x: string) => `<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr>${x}</w:p>`
    const code = '<w:r><w:rPr><w:vanish/></w:rPr><w:instrText xml:space="preserve"> TOC \\o </w:instrText></w:r>'
    const body = gone(chr('begin') + code + chr('separate')) + para('First entry') + para('Second entry') + gone(chr('end')) + para('end')
    const [page] = await layout(body)
    expect(lines(page).map((l) => l[1])).toEqual(['First entry', 'Second entry', 'end'])
    expect(await read(body)).toEqual([true, false, false, true, false])
  })

  test('the fingerprint of the file does not depend on it: a copy that edited beside it and one that did the same agree, and saving keeps it', async () => {
    const src = await bareDocx(para('a') + hidden('secret') + para('b'))
    const copy = async () => {
      const events: { event: string; data: any }[] = []
      const engine = new Engine((event, data) => events.push({ event, data }))
      await engine.open(src, {})
      await engine.call('docx.start', [])
      const ps = paragraphs(events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data))
      const edit = (p: Paragraph, text: string, keep: boolean) => engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([{ ...p, ...(keep ? {} : { gone: undefined }), runs: text ? [{ t: 'text', text, s: {} }] : p.runs, edited: true }])] }])
      return { ps, edit, digest: () => engine.call('collab.digest', []) as Promise<string>, save: () => engine.call('save', []) as Promise<Blob> }
    }
    const [x, y] = [await copy(), await copy()]
    for (const c of [x, y]) await c.edit(c.ps[0], 'A', true)
    // (the same paragraph written back with and without the mark of the view)
    await x.edit(x.ps[1], '', true)
    await y.edit(y.ps[1], '', false)
    expect(await x.digest()).toBe(await y.digest())
    const zip = await ZipArchive.open(new BlobSource(await x.save()))
    expect(new TextDecoder().decode(await zip.bytes('word/document.xml'))).toContain('secret')
  })
})

describe('the space between the two that are seen around a hidden one (#665)', () => {
  const sp = (before: number, after: number, more = '') => `${more}<w:spacing w:before="${before * 20}" w:after="${after * 20}" w:line="400" w:lineRule="exact"/>`
  const off = hidden('Hidden', sp(40, 30))
  const styles = '<w:style w:type="paragraph" w:styleId="Same"><w:name w:val="Same"/><w:pPr><w:contextualSpacing/></w:pPr></w:style>'
  const same = '<w:pStyle w:val="Same"/>'
  const bodies: [string, (between: string) => string][] = [
    ['the larger of theirs', (x) => para('one', sp(0, 15)) + x + para('two', sp(20, 0)) + para('three', sp(0, 0))],
    ['none between two of one style that leave it out', (x) => para('one', sp(0, 15, same)) + x + para('two', sp(20, 0, same))],
    ['in a cell', (x) => tbl([cell(para('one', sp(0, 15)) + x + para('two', sp(20, 0)))]) + para('end')],
    ['at the start and the end of a text', (x) => x + para('one', sp(20, 15)) + x + para('two', sp(10, 5))],
  ]
  for (const [name, body] of bodies)
    test(`${name}, as if it were not in the file`, async () => {
      const [page] = await layout(body(off), { styles })
      const [plain] = await layout(body(''), { styles })
      expect(lines(page)).toEqual(lines(plain))
    })

  test('in a header too', async () => {
    const header = (x: string) => ({
      files: { 'word/header1.xml': wordPart('hdr', para('one', sp(0, 15)) + x + para('two', sp(20, 0))) },
      types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
      rels: '<Relationship Id="rH1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
      sectPr: '<w:headerReference w:type="default" r:id="rH1"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="360" w:footer="720" w:gutter="0"/>',
    })
    const [page] = await layout(para('body'), header(off))
    const [plain] = await layout(para('body'), header(''))
    expect(lines(page)).toEqual(lines(plain))
  })
})

describe('a row hidden in the table properties and "keep with next"', () => {
  test('a table with hidden rows and rows that keep together lays out', async () => {
    const keep = para('kept', '<w:keepNext/>')
    const row = (x: string, trPr = '') => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cell(x)}</w:tr>`
    const body = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${row(keep)}${row(para('out'), '<w:hidden/>')}${row(keep)}${row(para('last'))}</w:tbl>`
    const [page] = await layout(body)
    expect(lines(page).map(([, t]) => t)).toEqual(['kept', 'kept', 'last'])
  })
})

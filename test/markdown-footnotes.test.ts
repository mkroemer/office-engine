/** Footnotes of a Markdown file (#841): read as footnotes, held in the document, and saved as they were written. */
import { describe, expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { unitsOfSource } from '../src/core/markdown/held'
import { saveMarkdown } from '../src/core/markdown/save'
import { OpcPackage } from '../src/core/opc'
import { plainToOffice } from '../src/core/plain'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { render } from '../packages/markdown/src/index'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { docxToMarkdown, docxToText, pictureData } from '../src/react/file/text'
import { testFont } from './font-builder'
import { unzip } from './xlsx-builder'

type Notes = { foot: Map<string, Block[]>; end: Map<string, Block[]> }

/** the document a Markdown file opens as, its footnotes and an editor on it */
async function open(md: string) {
  const client = await DocumentClient.open(new File([md], 'a.md'), { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  const notes = (await client.call('docx.notes')) as Notes
  const save = async () => {
    const { text, lost } = saveMarkdown(md, st.blocks, await pictureData(st.blocks, (t) => client.call('part', t) as Promise<Blob>))
    return { text, lost: lost.map((l) => l.what) }
  }
  return { client, st, ed, notes, save }
}
type Doc = Awaited<ReturnType<typeof open>>

const paragraphs = (blocks: Block[], at = ''): [string, Paragraph][] =>
  blocks.flatMap((b, i): [string, Paragraph][] =>
    b.t === 'p' ? [[at + i, b]] : b.t === 'tbl' ? (b as Table).rows.flatMap((r, ri) => r.cells.flatMap((c, ci) => paragraphs(c.blocks, `${at}${i}.${ri}.${ci}.`))) : [],
  )
/** what a paragraph shows, the mark of footnote 1 as `⟦1⟧` */
const said = (p: Paragraph) => p.runs.map((r) => (r.t === 'ref' && r.note?.[0] === 'foot' ? `⟦${r.text || r.note[1]}⟧` : 'text' in r ? r.text : '▣')).join('')
const shown = (blocks: Block[]) => paragraphs(blocks).map(([, p]) => said(p))
const noteTexts = (d: Doc) => [...d.notes.foot].map(([id, blocks]) => [id, ...shown(blocks).map((t) => t.trim())])
async function read(md: string) {
  const d = await open(md)
  const out = { text: shown(d.st.blocks), notes: noteTexts(d) }
  d.client.destroy()
  return out
}
const spot = (d: Doc, word: string, end = true): { pa: string; o: number } => {
  const [pa, p] = paragraphs(d.st.blocks).find(([, p]) => runsText(p.runs as RRun[]).includes(word))!
  return { pa, o: runsText(p.runs as RRun[]).indexOf(word) + (end ? word.length : 0) }
}
const caret = (at: { pa: string; o: number }): Sel => ({ a: at, f: at })
/** the file after an edit */
async function edited(md: string, act: (d: Doc) => void) {
  const d = await open(md)
  act(d)
  const out = await d.save()
  d.ed.undo()
  expect(await d.save()).toEqual({ text: md, lost: [] })
  d.client.destroy()
  return out
}

describe('a mark with a definition is a footnote', () => {
  test('the mark is a number, the text is in the document as its note', async () => {
    expect(await read('One.[^a] Two.[^b] One again.[^a]\n\n[^b]: Second *note*.\n[^a]: First note.\n\nEnd\n')).toEqual({
      text: ['One.⟦1⟧ Two.⟦2⟧ One again.⟦1⟧', 'End'],
      notes: [['1', 'First note.'], ['2', 'Second note.']],
    })
  })
  const rows: [string, string, string[], string[][]][] = [
    ['in a heading, bold text, a link, a list and a table', '# H[^1]\n\n**b[^2]** [l[^3]](https://e.org)\n\n- i[^4]\n\n| a | b |\n|---|---|\n| c[^5] | d |\n\n[^1]: n1\n[^2]: n2\n[^3]: n3\n[^4]: n4\n[^5]: n5\n', ['H⟦1⟧', 'b⟦2⟧ l⟦3⟧', 'i⟦4⟧', 'a', 'b', 'c⟦5⟧', 'd'], [['1', 'n1'], ['2', 'n2'], ['3', 'n3'], ['4', 'n4'], ['5', 'n5']]],
    ['of several paragraphs, a list and code', 'x[^1]\n\n[^1]: one\n    lazy\n\n    two\n\n    - three\n\n        four\n\nafter\n', ['x⟦1⟧', 'after'], [['1', 'one lazy', 'two', 'three', 'four']]],
    ['the label in another case, and with characters of its own', 'x[^Ab-c.1] y[^ä]\n\n[^aB-C.1]: n\n[^Ä]: m\n', ['x⟦1⟧ y⟦2⟧'], [['1', 'n'], ['2', 'm']]],
    ['before its mark, in a quote', '> [^1]: n\n\nx[^1]\n', ['x⟦1⟧'], [['1', 'n']]],
    ['of no text', 'x[^1]\n\n[^1]:\n', ['x⟦1⟧'], [['1', '']]],
  ]
  for (const [name, md, text, notes] of rows) test(name, async () => expect(await read(md)).toEqual({ text, notes }))
})

describe('what stays text', () => {
  const rows: [string, string, string[], string[][]][] = [
    ['a mark without a definition', 'x[^1] and ^y^\n', ['x[^1] and ^y^'], []],
    ['a definition without a mark', 'x\n\n[^1]: n\n', ['x', '[^1]: n'], []],
    ['a definition of an address without a mark, next to a link of the same words', 'x [^1] [a]\n\n[^2]: https://e.org\n\n[a]: https://e.org\n', ['x [^1] a', '[^2]: https://e.org'], []],
    ['a second definition of a label', 'x[^1]\n\n[^1]: n\n\n[^1]: m\n', ['x⟦1⟧', '[^1]: m'], [['1', 'n']]],
    ['a mark in code, one escaped, one with a space', 'x[^1] `[^1]` \\[^1] [^ 1]\n\n[^1]: n\n', ['x⟦1⟧ [^1] [^1] [^ 1]'], [['1', 'n']]],
    ['a definition in the text of another, or on the line of an item', 'x[^1] y[^2]\n\n[^1]: [^2]: a b\n\n- [^2]: c d\n', ['x⟦1⟧ y[^2]', '[^2]: c d'], [['1', '[^2]: a b']]],
    ['a definition of which only another of no mark speaks', 'x\n\n[^2]: b b\n\n[^1]: a[^2]\n', ['x', '[^1]: a⟦1⟧'], [['1', 'b b']]],
    ['a mark in the text of a footnote', 'x[^1]\n\n[^1]: n[^2]\n\n[^2]: m\n', ['x⟦1⟧', '[^2]: m'], [['1', 'n[^2]']]],
    ['one in a fence', 'x[^1]\n\n```\n[^1]: n\n```\n', ['x[^1]', '[^1]: n'], []],
  ]
  for (const [name, md, text, notes] of rows) test(name, async () => expect(await read(md)).toEqual({ text, notes }))
})

test('the document is a whole Word file: the notes in their part, with their links and pictures', async () => {
  const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
  const parts = await unzip(await plainToOffice(`x[^1] [t](https://body.example)\n\n[^1]: [n](https://note.example) ![p](${PNG})\n`, 'markdown'))
  expect(await parts.text('word/document.xml')).toContain('<w:footnoteReference w:id="1"/>')
  expect(await parts.text('word/footnotes.xml')).toMatch(/w:type="separator"[^]*<w:footnote w:id="1">/)
  expect(await parts.text('word/_rels/document.xml.rels')).toContain('body.example')
  expect(await parts.text('word/_rels/document.xml.rels')).not.toContain('note.example')
  expect(await parts.text('word/_rels/footnotes.xml.rels')).toMatch(/note\.example[^]*media\//)
  expect(await parts.text('[Content_Types].xml')).toContain('/word/footnotes.xml')
  // (and none of it without footnotes)
  expect((await unzip(await plainToOffice('x[^1]\n', 'markdown'))).paths.join()).not.toContain('footnotes')
})

test('the PDF has the note at the foot of the page its mark is on', async () => {
  const blob = await plainToOffice('Text[^1]\n\n[^1]: Note\n', 'markdown')
  const input = await readDocx(await DocxDocument.open(new OpcPackage(await ZipArchive.open(new BlobSource(blob))), 'word/document.xml'))
  const [page] = await docxPages(input, { fonts: new FontBook([{ family: 'Calibri', src: testFont({ family: 'Calibri', advance: 1000, space: 500 }) }]), part: async () => null, onWarning: () => {} })
  const texts = (items: DrawItem[]): Extract<DrawItem, { t: 'text' }>[] => items.flatMap((it) => (it.t === 'text' ? [it] : it.t === 'group' ? texts(it.items) : []))
  const all = texts(page.items)
  expect(all.map((t) => t.text).join('')).toMatch(/Text1.*1.*Note/)
  expect(all.find((t) => t.text.includes('Note'))!.y).toBeGreaterThan(900)
})

test('the PDF has a note with several marks once, on the page of the first: in a paragraph, a list, the rows of a table, on later pages', async () => {
  const pdf = async (md: string) => {
    const input = await readDocx(await DocxDocument.open(new OpcPackage(await ZipArchive.open(new BlobSource(await plainToOffice(md, 'markdown')))), 'word/document.xml'))
    const pages = await docxPages(input, { fonts: new FontBook([{ family: 'Calibri', src: testFont({ family: 'Calibri', advance: 600, space: 300 }) }]), part: async () => null, onWarning: () => {} })
    const texts = (items: DrawItem[]): string => items.map((it) => (it.t === 'text' ? it.text : it.t === 'group' ? texts(it.items) : '')).join('')
    return pages.map((p) => texts(p.items))
  }
  const notes = '\n\n[^1]: Alpha.\n[^2]: Beta.\n'
  for (const md of ['a[^1] b[^1] c[^2] d[^1]', 'a[^1]\n\nb[^1] c[^2]', '- a[^1]\n- b[^1]\n- c[^2]', '| a[^1] | b[^1] |\n| - | - |\n| c[^1] | d[^2] |', '| a[^1] |\n| - |\n| x |\n\nb[^2] c[^1]']) {
    const all = (await pdf(md + notes)).join()
    expect([md, all.split('Alpha').length - 1, all.split('Beta').length - 1]).toEqual([md, 1, 1])
  }
  const long = await pdf(`first[^1]\n\n${'text\n\n'.repeat(80)}last[^1] and[^2]${notes}`)
  expect(long.map((t) => [t.includes('Alpha'), t.includes('Beta')])).toEqual([[true, false], ...long.slice(2).map(() => [false, false]), [false, true]])
  // (and it takes its room once: rows that all call it stand on as many pages as without it, but for the note itself)
  const rows = (mark: string) => `| h |\n| - |\n${`| x${mark} |\n`.repeat(100)}`
  expect((await pdf(rows('[^1]') + notes)).length).toBe((await pdf(rows('') + '\nx[^1]' + notes)).length)
})

describe('a save', () => {
  const MD = '---\ntitle: x\n---\n\nFirst word[^long-name] and second[^2].\n\n[^2]:   Kept   as *it* is,\n      also here.\n\n    And __here__.\n\nMiddle.\n\n[^long-name]: Long.\n\nLast.\n'
  for (const [name, md] of [['as it is', MD], ['with CRLF', MD.replaceAll('\n', '\r\n')], ['with a byte order mark', `\ufeff${MD}`]] as const)
    test(`of text changed elsewhere keeps every other character: ${name}`, async () => {
      for (const word of ['First', 'Middle', 'Last']) expect(await edited(md, (d) => opInsert(d.ed, caret(spot(d, word)), '!'))).toEqual({ text: md.replace(word, `${word}!`), lost: [] })
    })
  test('text typed next to a mark', async () => {
    expect((await edited(MD, (d) => opInsert(d.ed, caret(spot(d, 'word')), ' more'))).text).toBe(MD.replace('word', 'word more'))
  })
  test('a mark deleted takes its definition along, others stay', async () => {
    const md = 'a[^1] b[^2] c[^1]\n\n[^1]: one\n\n[^2]: two\n\nend\n'
    const cut = (word: string) => edited(md, (d) => { const at = spot(d, word); opDelete(d.ed, { a: at, f: { ...at, o: at.o + 1 } }) })
    expect(await cut(' b')).toEqual({ text: 'a[^1] b c[^1]\n\n[^1]: one\n\nend\n', lost: [] })
    // (the first of two marks: the note is still called)
    expect(await cut('a')).toEqual({ text: 'a b[^2] c[^1]\n\n[^1]: one\n\n[^2]: two\n\nend\n', lost: [] })
  })
  test('Backspace after a mark deletes it whole', async () => {
    expect((await edited('a[^1]b\n\n[^1]: one\n', (d) => opBackspace(d.ed, caret(spot(d, 'b', false))))).text.trim()).toBe('ab')
  })
  test('a definition without a mark is edited as the text it is', async () => {
    const md = 'x\n\n[^1]: some words\n[m]: https://e.org\n\n[^2]: more\n    text\n'
    for (const word of ['some', 'text']) expect(await edited(md, (d) => opInsert(d.ed, caret(spot(d, word)), '!'))).toEqual({ text: md.replace(word, `${word}!`), lost: [] })
  })
  test('text typed like a mark stays text', async () => {
    const { text } = await edited('a[^1] b\n\n[^1]: one\n', (d) => opInsert(d.ed, caret(spot(d, ' b')), ' [^1]'))
    expect((await read(text)).text).toEqual(['a⟦1⟧ b [^1]'])
  })
})

test('a download has the notes', async () => {
  const d = await open('a[^x] b[^y]\n\n[^x]: one\n[^y]: two\n')
  const around = { meta: null, notes: d.notes }
  expect(docxToMarkdown(d.st.blocks, undefined, { around })).toBe('a[^1] b[^2]\n\n[^1]: one\n\n[^2]: two\n')
  expect(docxToText(d.st.blocks, around)).toMatch(/one[^]*two/)
  d.client.destroy()
})

test('a hostile file takes no time: thousands of marks, definitions and open brackets', async () => {
  const n = 5000
  const many = Array.from({ length: n }, (_, i) => `x[^${i}]`).join(' ') + '\n\n' + Array.from({ length: n }, (_, i) => `[^${i}]: n${i}`).join('\n') + '\n'
  const at = performance.now()
  expect(render(many).match(/<li id="fn-/g)).toHaveLength(n)
  for (const md of ['[^'.repeat(50_000), '[^1]'.repeat(50_000) + '\n\n[^1]: a\n', '[^1]:'.repeat(20_000), '[^1]: x\n'.repeat(20_000), '> '.repeat(500) + '[^1]: a[^1]']) render(md)
  // (the spaces between them are looked at once each)
  for (const mark of ['[^1]', '$x$']) unitsOfSource(`a [x${` ${mark}`.repeat(20_000)} y](https://e.org)\n\n[^1]: a\n`)
  expect(performance.now() - at).toBeLessThan(5000)
})

describe('@office-engine/markdown', () => {
  test('footnotes as GitHub writes them, and as text with `footnotes: false`', () => {
    const md = 'x[^a] y[^a]\n\n[^a]: the note\n'
    const html = render(md)
    expect(html).toContain('<sup class="footnote-ref"><a href="#fn-a" id="fnref-a" data-footnote-ref>1</a></sup>')
    expect(html).toContain('id="fnref-a-2"')
    expect(html).toContain('<section class="footnotes" data-footnotes>')
    expect(html.match(/ data-footnote-backref /g)).toHaveLength(2)
    expect(render(md, { footnotes: false })).not.toMatch(/<sup|<section/)
    expect(render(md, { footnotes: false })).toContain('x[^a] y[^a]')
  })
  test('nothing of a label or a note gets out of the HTML', () => {
    const html = render('x[^"><img/src=x>]\n\n[^"><img/src=x>]: <script>alert(1)</script> [l](javascript:alert(1))\n')
    expect(html).not.toMatch(/<img|<script|javascript:/)
  })
})

test('a mark in the text of a link: the link stays as it is written when something else is edited, a formula in one too', async () => {
  for (const link of ['[li[^1]nk](https://e.org "T")', '[li$x$nk](https://e.org)'])
    expect(await edited(`a ${link} b[^1]\n\nEnd\n\n[^1]: Note.\n`, (d) => opInsert(d.ed, caret(spot(d, 'End')), '!'))).toEqual({ text: `a ${link} b[^1]\n\nEnd!\n\n[^1]: Note.\n`, lost: [] })
})

test('a mark in the text of a link: the paragraph edited, or the link copied, it is one link still, with its title', async () => {
  for (const link of ['[li[^1]nk](https://e.org "T")', '[li[^1]nk][r]', '[li$x$nk](https://e.org "T")']) {
    const md = `a ${link} b\n\nEnd\n\n[^1]: Note.\n\n[r]: https://e.org "T"\n`
    expect(await edited(md, (d) => opInsert(d.ed, caret(spot(d, 'a ')), 'Q'))).toEqual({ text: md.replace('a ', 'a Q'), lost: [] })
  }
  // (another text: the address stands, the mark too)
  const md = 'a [li[^1]nk](https://e.org) b\n\n[^1]: Note.\n'
  expect(await edited(md, (d) => opInsert(d.ed, caret({ pa: '0', o: 3 }), '!'))).toEqual({ text: md.replace('li', 'l!i'), lost: [] })
})

test('text with marks copied, cut or dragged within the document keeps them, as often as it is put in', async () => {
  const defs = '\n\n[^1]: One.\n\n[^b]: Two.\n'
  for (const text of ['one[^1]', '**bo[^1]ld**', '[li[^1]nk](https://e.org "T")', 'x $y$[^1]', 'one[^1][^b]', 'one[^1] and[^1]'])
    for (const how of ['copy', 'cut', 'drag'] as const) {
      const md = `S ${text} z[^b]\n\nEnd${defs}`
      const d = await open(md)
      const data = new Map<string, string>()
      const dt = { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
      const len = runsText((d.st.blocks[0] as Paragraph).runs as RRun[]).length
      const sel: Sel = { a: { pa: '0', o: 2 }, f: { pa: '0', o: len - 3 } }
      if (how === 'drag') d.ed.carry(sel, dt, false), d.ed.remove(sel)
      else d.ed.copy(sel, dt, how === 'cut')
      d.ed.pasteRich(caret({ pa: '1', o: 3 }), dt)
      d.ed.pasteRich(caret({ pa: '1', o: 0 }), dt)
      expect(await d.save()).toEqual({ text: `S ${how === 'copy' ? text : ''} z[^b]\n\n${text}End${text}${defs}`, lost: [] })
      while (d.ed.canUndo) d.ed.undo()
      expect((await d.save()).text).toBe(md)
      d.client.destroy()
    }
})

test('what comes to stand against a mark does not take it in: the space deleted before a bracket, a colon, behind a link by its label', async () => {
  const defs = '\n\n[^1]: Note.\n\n[r]: https://e.org "T"\n'
  for (const [md, at, want] of [['a[^1] (x) b', 2, 'a[^1]\\(x) b'], ['[^1] : b', 1, '[^1]\\: b'], ['a [r] [^1] b', 3, 'a [r][][^1] b'], ['a [li](https://e.org "T") [^1] b', 4, 'a [li](https://e.org "T")[^1] b']] as const) {
    expect(await edited(md + defs, (d) => opDelete(d.ed, { a: { pa: '0', o: at }, f: { pa: '0', o: at + 1 } }))).toEqual({ text: want + defs, lost: [] })
    expect((await read(want + defs)).notes).toEqual([['1', 'Note.']])
  }
})

describe('a mark in a code block, which holds text only', () => {
  const MD = '```\ncode\n```\n\nAlpha[^a] $x$ beta.\n\nEnd[^b]\n\n[^a]: The *note*.\n\n    Its second.\n\n[^b]: Other.\n'
  const TEXT = '```\ncodeAlpha[^a] $x$ beta.\n```\n\nEnd[^b]\n\n[^a]: The *note*.\n\n    Its second.\n\n[^b]: Other.\n'
  test('joined into it, from above and from below: the mark is its text, and the footnote stays as text', async () => {
    expect(await edited(MD, (d) => opBackspace(d.ed, caret({ pa: '1', o: 0 })))).toEqual({ text: TEXT, lost: [] })
    expect(await edited(MD, (d) => opDelete(d.ed, { a: spot(d, 'code'), f: { pa: '1', o: 0 } }))).toEqual({ text: TEXT, lost: [] })
    expect((await read(TEXT)).notes).toEqual([['1', 'Other.']])
    // (and a picture, which was gone without a word)
    const picture = '```\ncode\n```\n\nA ![pic](https://e.org/a.png)[^a]\n\n[^a]: Note.\n'
    expect(await edited(picture, (d) => opBackspace(d.ed, caret({ pa: '1', o: 0 })))).toEqual({ text: '```\ncodeA ![pic](https://e.org/a.png)[^a]\n```\n\n[^a]: Note.\n', lost: [] })
    // (a deletion that begins in the text above takes the block into the paragraph: there the mark is one)
    const above = 'Alpha[^a] beta\n\n```\ncode\n```\n\n[^a]: Note.\n'
    expect(await edited(above, (d) => opDelete(d.ed, { a: spot(d, ' b'), f: { pa: '1', o: 2 } }))).toEqual({ text: 'Alpha[^a] b`de`\n\n[^a]: Note.\n', lost: [] })
  })
  test('a paragraph given the look of a code block', async () => {
    const md = '```\ncode\n```\n\nAlpha[^a] beta.\n\n[^a]: Note.\n'
    const d = await open(md)
    d.ed.input.sel = () => caret({ pa: '1', o: 2 })
    d.ed.setPara({ style: (d.st.blocks[0] as Paragraph).sid })
    for (let i = 0; i < 300 && (d.st.blocks[1] as Paragraph).code === undefined; i++) await new Promise<void>((r) => setImmediate(r))
    expect(await d.save()).toEqual({ text: '```\ncode\n```\n\n```\nAlpha[^a] beta.\n```\n\n[^a]: Note.\n', lost: [] })
    d.ed.undo()
    expect(await d.save()).toEqual({ text: md, lost: [] })
    d.client.destroy()
  })
  test('a line with a mark and a picture, cut and pasted into it, keeps both', async () => {
    const d = await open('```\ncode\n```\n\nA ![pic](https://e.org/a.png)[^a] b\n\nEnd\n\n[^a]: Note.\n')
    const data = new Map<string, string>()
    const dt = { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
    d.ed.copy({ a: { pa: '1', o: 0 }, f: { pa: '1', o: 6 } }, dt, true)
    d.ed.pasteRich(caret({ pa: '0', o: 4 }), dt)
    for (let i = 0; i < 300 && (i < 4 || d.ed.busy); i++) await new Promise<void>((r) => setImmediate(r))
    expect(await d.save()).toEqual({ text: '```\ncodeA ![pic](https://e.org/a.png)[^a] b\n```\n\nEnd\n\n[^a]: Note.\n', lost: [] })
    d.client.destroy()
  })
  test('pasted and dragged into it; called elsewhere too, the footnote is one', async () => {
    const md = '```\ncode\n```\n\nAlpha[^a] beta.\n[^a]: Note.\n'
    const data = new Map<string, string>()
    const dt = { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
    const put = (cut: boolean) => async (d: Doc) => {
      d.ed.copy({ a: { pa: '1', o: 0 }, f: { pa: '1', o: 6 } }, dt, cut)
      d.ed.pasteRich(caret({ pa: '0', o: 2 }), dt)
      for (let i = 0; i < 300 && (i < 4 || d.ed.busy); i++) await new Promise<void>((r) => setImmediate(r))
    }
    for (const [cut, want] of [[false, '```\ncoAlpha[^a]de\n```\n\nAlpha[^a] beta.\n[^a]: Note.\n'], [true, '```\ncoAlpha[^a]de\n```\n\nbeta.\n\n[^a]: Note.\n']] as const) {
      const d = await open(md)
      await put(cut)(d)
      expect(await d.save()).toEqual({ text: want, lost: [] })
      while (d.ed.canUndo) d.ed.undo()
      expect(await d.save()).toEqual({ text: md, lost: [] })
      d.client.destroy()
    }
  })
})

test('a space beside a mark or a formula in the text of a link: the link stays one', async () => {
  const defs = '\n\nEnd\n\n[^1]: Note.\n\n[^2]: Two.\n\n[r]: https://e.org "T"\n'
  for (const it of ['[^1] text', 'link [^1]text', 'link [^1] text', 'link[^1] [^2] text', 'li **bo [^1] ld** nk', '$x$ text', 'link $x$ text', 'link $x$ [^1] text'].map((t) => (/^[l]/.test(t) ? t : 'link' + t)))
    for (const tail of ['(https://e.org)', '(https://e.org "T")', '[r]']) {
      const md = `a [${it}]${tail} b[^1][^2]${defs}`
      expect(await edited(md, (d) => opInsert(d.ed, caret(spot(d, 'End')), 'Q'))).toEqual({ text: md.replace('End', 'EndQ'), lost: [] })
      expect(await edited(md, (d) => opInsert(d.ed, caret({ pa: '0', o: 0 }), 'Q'))).toEqual({ text: 'Q' + md, lost: [] })
    }
})

describe('a link by its label right behind a mark', () => {
  const file = (line: string) => `${line}\n\n[r]: https://e.org/r "T"\n\n[^d]: Note.\n`
  // (`[^D][r]` is a link with the text `^D`, on GitHub too: the note would be gone)
  const rows: [string, number, number, string][] = [
    ['w [^D] [r]', 3, 4, 'w [^D][&#114;](https://e.org/r "T")'],
    ['w [^D] and [r][] x', 3, 8, 'w [^D][&#114;](https://e.org/r "T") x'],
    ['**w [^D] [r]**', 3, 4, '**w [^D][&#114;](https://e.org/r "T")**'],
    ['w [^D] [text][r]', 3, 4, 'w [^D][text][r]'],
    ['w **[^D]** [r]', 3, 4, 'w **[^D]**[r]'],
  ]
  for (const [line, from, to, saved] of rows)
    test(line, async () => {
      const cut = (d: Doc) => opDelete(d.ed, { a: { pa: '0', o: from }, f: { pa: '0', o: to } })
      expect(await edited(file(line), cut)).toEqual({ text: file(saved), lost: [] })
      expect((await read(file(saved))).notes).toEqual([['1', 'Note.']])
    })
})

describe('a `[^label]` that no definition belongs to is text, and stays as it is written', () => {
  test('behind a link by its label, in emphasis: the link stays as it is', async () => {
    const out = await edited('<div>\nw0 **w1** [r]*[^x]*\n</div>\n\n[r]: https://e.org/r\n', (d) => opInsert(d.ed, caret(spot(d, 'w0', false)), 'Q'))
    expect(out.text).toContain(' [r]<em>[^x]</em>')
    expect(out.text).not.toContain('[]')
  })
  const NOTE = '\n\n[^1]: Note.\n'
  /** Backspace at the start of paragraph `pa` */
  const join = (pa: string) => (d: Doc) => void opBackspace(d.ed, caret({ pa, o: 0 }))
  const EDITS: [string, string, (d: Doc) => void | Promise<void>, string][] = [
    ['joined to a quote', '> quoted text\n\n[^todo] stays', join('1'), '> quoted text[^todo] stays'],
    ['joined to a paragraph', 'one\n\nsee [^todo] here', join('1'), 'onesee [^todo] here'],
    ['joined from above', 'one [^todo]\n\ntwo [^x]', (d) => opDelete(d.ed, { a: { pa: '0', o: 11 }, f: { pa: '1', o: 0 } }), 'one [^todo]two [^x]'],
    ['split before it', 'one [^todo] two', (d) => opEnter(d.ed, caret({ pa: '0', o: 4 })), 'one\n\n[^todo] two'],
    ['split behind it', 'one [^todo] two', (d) => opEnter(d.ed, caret({ pa: '0', o: 11 })), 'one [^todo]\n\ntwo'],
    ['cut and pasted', 'one [^todo] two\n\nend', (d) => move(d, { a: { pa: '0', o: 4 }, f: { pa: '0', o: 12 } }, { pa: '1', o: 0 }), 'one two\n\n[^todo] end'],
    ['in a heading', '# one\n\nsee [^todo]', join('1'), '# onesee [^todo]'],
    ['in an item', '- one\n- see [^todo]\n\nend [^x]', join('2'), '- one\n- see [^todo]end [^x]'],
    ['in a cell', '| a [^todo] | b |\n| - | - |\n| c | d |', (d) => opInsert(d.ed, caret({ pa: '0.0.0.0', o: 1 }), 'Q'), '| aQ [^todo] | b |\n| - | - |\n| c | d |'],
    ['in the text of a link', 'one\n\nsee [a [^todo] b](https://e.org) [^x]', join('1'), 'onesee [a [^todo] b](https://e.org) [^x]'],
    ['with other letters', 'one [^Todo]\n\nsee [^todo] [^TODO]', join('1'), 'one [^Todo]see [^todo] [^TODO]'],
  ]
  async function move(d: Doc, from: Sel, to: { pa: string; o: number }) {
    const data = new Map<string, string>()
    const dt = { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
    d.ed.copy(from, dt, true)
    d.ed.pasteRich(caret(to), dt)
    for (let i = 0; i < 300 && (i < 4 || d.ed.busy); i++) await new Promise<void>((r) => setImmediate(r))
  }
  for (const [what, md, act, want] of EDITS)
    test(what, async () => {
      // (in a file with a footnote too)
      for (const end of ['\n', `\n\nx[^1]${NOTE}`]) {
        const d = await open(md + end)
        await act(d)
        expect(await d.save()).toEqual({ text: want + end, lost: [] })
        d.client.destroy()
      }
    })
  test('a definition nobody calls, joined: text, its own and what refers to no definition', async () => {
    expect(await edited('[^x]: one\n\ntwo [^y]\n', join('1'))).toEqual({ text: '[^x]: onetwo [^y]\n', lost: [] })
    expect(await edited('one\n\n[^x]: two [^y]\n', join('1'))).toEqual({ text: 'one[^x]: two [^y]\n', lost: [] })
    // (an item's text defines none)
    expect(await edited(`- [^x]: one\n\ntwo\n\n[^X] [^1]${NOTE}`, join('2'))).toEqual({ text: `- [^x]: one\n\ntwo[^X] [^1]${NOTE}`, lost: [] })
    expect(await edited(`a\n\n[^x][^1] b${NOTE}`, join('1'))).toEqual({ text: `a[^x][^1] b${NOTE}`, lost: [] })
  })
  test('a mark keeps the letters it is written with', async () => {
    const def = '\n\n[^note]: Text.\n'
    expect(await read(`A[^Note] b[^note]${def}`)).toEqual({ text: ['A⟦1⟧ b⟦1⟧'], notes: [['1', 'Text.']] })
    expect(await edited(`One\n\ntwo[^Note] x[^note]${def}`, join('1'))).toEqual({ text: `Onetwo[^Note] x[^note]${def}`, lost: [] })
    // (one of them deleted: the others)
    expect(await edited(`One[^NOTE]\n\ntwo[^NOTE] x${def}`, (d) => opDelete(d.ed, { a: { pa: '0', o: 1 }, f: { pa: '1', o: 0 } }))).toEqual({ text: `Otwo[^NOTE] x${def}`, lost: [] })
  })
})

test('a link around a mark or a formula only is in the file as long as its line is, and said when it is not', async () => {
  const defs = '\n\nEnd\n\n[^1]: Note.\n'
  for (const it of ['[^1]', '**[^1]**', '$x$', ' [^1] ']) {
    const md = `a[^1] [${it}](https://e.org) b${defs}`
    expect(await edited(md, () => {})).toEqual({ text: md, lost: [] })
    expect(await edited(md, (d) => opInsert(d.ed, caret(spot(d, 'End')), 'Q'))).toEqual({ text: md.replace('End', 'EndQ'), lost: [] })
  }
})

test('a definition that is text stays that text, whatever is typed at it', async () => {
  const md = 'a[^1]\n\n[^1]: Note.\n\n[^1]: Second.\n\n[^2]: Uncalled.\n\n[^2]: Again.\n'
  for (const [pa, o, t] of [['1', 0, 'Q'], ['1', 0, 'Q '], ['1', 4, 'Q'], ['1', 11, 'Q'], ['2', 0, 'Q'], ['2', 4, 'Q'], ['3', 0, 'Q '], ['3', 5, 'Q']] as const) {
    const d = await open(md)
    opInsert(d.ed, caret({ pa, o }), t)
    const { text, lost } = await d.save()
    expect(lost).toEqual([])
    const again = await open(text)
    expect(shown(again.st.blocks)).toEqual(shown(d.st.blocks))
    expect(noteTexts(again)).toEqual([['1', 'Note.']])
    d.client.destroy()
    again.client.destroy()
  }
})

test('a mark that begins a heading or a cell is one before a ":" too', async () => {
  const md = '# [^1]: x\n\n| [^1]: h | b |\n| - | - |\n| [^1]: c | d |\n\n[^1]: Note.\n'
  expect(await read(md)).toEqual({ text: ['⟦1⟧: x', '⟦1⟧: h', 'b', '⟦1⟧: c', 'd'], notes: [['1', 'Note.']] })
  expect(await edited(md, (d) => opInsert(d.ed, caret({ pa: '0', o: 4 }), 'Q'))).toEqual({ text: md.replace('x', 'xQ'), lost: [] })
  expect(render(md)).toMatch(/<h1[^>]*><sup.*<td><sup/s)
})

test('a link with a title and a mark in its text pasted into another file keeps the title; the mark stays behind', async () => {
  const d = await open('a [li[^1]nk](https://e.org "T") b\n\n[^1]: Note.\n')
  const other = await open('Z\n')
  const data = new Map<string, string>()
  const dt = { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
  d.ed.copy({ a: { pa: '0', o: 2 }, f: { pa: '0', o: 7 } }, dt, false)
  other.ed.pasteRich(caret({ pa: '0', o: 1 }), dt)
  for (let i = 0; i < 300 && (i < 4 || other.ed.busy); i++) await new Promise<void>((r) => setImmediate(r))
  expect(await other.save()).toEqual({ text: 'Z[link](https://e.org "T")\n', lost: [] })
  d.client.destroy()
  other.client.destroy()
})

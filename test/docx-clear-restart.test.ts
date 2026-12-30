/** "Clear formatting" gives text the look of its style again, and a numbered item can be the first of its list again (#346) */
import { expect, test } from 'bun:test'
import type { Block, Paragraph, RunStyle } from '../src/core/docx/types'
import { saveMarkdown } from '../src/core/markdown/save'
import { opEnter, opInsert } from '../src/react/edit/input'
import { plen, type RRun } from '../src/react/edit/rich'
import { bareDocx, listParts, para, wordPart, type DocxParts } from './docx-builder'
import { docxRoom } from './docx-room'
import { caret, load, textOf } from './docx-table-harness'

const STYLES =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="22"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="2F5496"/><w:sz w:val="36"/></w:rPr></w:style>' +
  '<w:style w:type="character" w:styleId="Emphasis"><w:name w:val="Emphasis"/><w:rPr><w:i/></w:rPr></w:style>'
const LOUD = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/><w:b/><w:i/><w:caps/><w:strike/><w:color w:val="FF0000"/><w:spacing w:val="40"/><w:sz w:val="40"/><w:highlight w:val="yellow"/><w:u w:val="single"/><w:vertAlign w:val="superscript"/>'
const run = (t: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${t}</w:t></w:r>`
const p = (inner: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inner}</w:p>`
const open = async (body: string, parts: DocxParts = {}) => load(await bareDocx(body, { styles: STYLES, ...parts }))
const look = (q: Block, i = 0) => {
  const { font, sz, b, color, ...s } = ((q as Paragraph).runs[i] as { s: RunStyle }).s
  return [font?.split(',')[0].replace(/["']/g, ''), sz, !!b, color?.toLowerCase(), Object.entries(s).filter(([, v]) => v && v !== 'none').map(([k]) => k)]
}
const clear = async (d: Awaited<ReturnType<typeof open>>, a: string, ao: number, f: string, fo: number) => {
  d.ed.input.lastSel = { a: { pa: a, o: ao }, f: { pa: f, o: fo } }
  d.ed.clearFormat()
  await d.settle()
}

for (const [name, pPr, want] of [
  ['of the normal text', '', ['Georgia', 11, false, undefined, []]],
  ['of a heading', '<w:pStyle w:val="Heading1"/>', ['Georgia', 18, true, '#2f5496', []]],
] as const)
  test(`Clear formatting leaves what the style says, ${name}: in the file too, and one Undo gives it back`, async () => {
    const d = await open(p(run('loud', LOUD), pPr) + para('x'))
    const was = look(d.blocks[0])
    await clear(d, '0', 0, '0', 4)
    expect(look(d.blocks[0])).toEqual([...want] as never)
    expect((await d.xml()).match(/<w:r>.*?<\/w:r>/)![0]).toBe('<w:r><w:t xml:space="preserve">loud</w:t></w:r>')
    d.ed.undo()
    await d.settle()
    expect(look(d.blocks[0])).toEqual(was)
    d.close()
  })

test('Clear formatting takes a character style off; the language stays; a format set after it is written', async () => {
  const d = await open(p(run('soft', '<w:rStyle w:val="Emphasis"/><w:lang w:val="de-DE"/>') + run('gone', '<w:b/><w:vanish/>') + run('rest', '<w:b/>')))
  await clear(d, '0', 0, '0', 4)
  let xml = await d.xml()
  expect(xml).not.toContain('Emphasis')
  expect(xml).toContain('<w:rPr><w:lang w:val="de-DE"/></w:rPr>')
  // (what was not selected keeps its own)
  expect(xml).toContain('<w:rPr><w:b/><w:vanish/></w:rPr>')
  expect(xml).toMatch(/<w:b\/><\/w:rPr><w:t[^>]*>rest/)
  d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 4 } }
  d.ed.setSize(30)
  await d.settle()
  xml = await d.xml()
  expect(xml).toMatch(/<w:lang w:val="de-DE"\/>.*soft/)
  expect(xml).toContain('<w:sz w:val="60"/>')
  d.close()
})

test('Clear formatting on a link: the font goes, it still looks like a link, and is one', async () => {
  const d = await open(p(run('plain')))
  d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 5 } }
  await d.ed.setLink('https://example.org')
  d.ed.setFont('Courier New')
  d.ed.toggle('b')
  await d.settle()
  await clear(d, '0', 0, '0', 5)
  expect(look(d.blocks[0])).toEqual(['Georgia', 11, false, '#0563c1', ['u']])
  expect(((d.blocks[0] as Paragraph).runs[0] as { href?: string }).href).toBe('https://example.org')
  const again = await d.reopen()
  expect(look(again.blocks[0])).toEqual(['Georgia', 11, false, '#0563c1', ['u']])
  d.close(), again.close()
})

const note = (kind: 'footnote' | 'endnote', text: string) => `<w:${kind} w:id="2"><w:p><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:${kind}Ref/></w:r><w:r><w:t>${text}</w:t></w:r></w:p></w:${kind}>`
const NOTES: DocxParts = {
  styles: STYLES + '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style><w:style w:type="character" w:styleId="Platzhaltertext"><w:name w:val="Placeholder Text"/><w:rPr><w:color w:val="808080"/></w:rPr></w:style><w:style w:type="character" w:styleId="Hidden"><w:name w:val="Hidden"/><w:rPr><w:vanish/></w:rPr></w:style>',
  files: { 'word/footnotes.xml': wordPart('footnotes', note('footnote', 'foot')), 'word/endnotes.xml': wordPart('endnotes', note('endnote', 'end')) },
  rels: ['footnotes', 'endnotes'].map((n) => `<Relationship Id="r${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${n}" Target="${n}.xml"/>`).join(''),
  types: ['footnotes', 'endnotes'].map((n) => `<Override PartName="/word/${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${n}+xml"/>`).join(''),
}
/** all of the document cleared: what a run with `mark` in it is saved as */
const cleared = async (body: string, all: boolean, pa = '0') => {
  const d = await open(body, NOTES)
  const len = (i: number) => plen((d.blocks[i] as Paragraph).runs as RRun[])
  const end = d.blocks.length - 1
  if (all) d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: String(end), o: len(end) } }
  else d.ed.input.lastSel = { a: { pa, o: 0 }, f: { pa, o: len(Number(pa)) } }
  d.ed.clearFormat()
  await d.settle()
  const xml = await d.xml()
  const of = (mark: string) => [...xml.matchAll(/<(?:w|m):r>.*?<\/(?:w|m):r>/g)].map((m) => m[0]).find((r) => r.includes(mark))
  return { d, xml, of }
}

test('Clear formatting: the mark of a footnote or an endnote keeps its style, or its own raised place, and loses the rest', async () => {
  const mark = (kind: string, rPr: string) => `<w:r><w:rPr>${rPr}</w:rPr><w:${kind}Reference w:id="2"/></w:r>`
  const body = p(run('text', LOUD) + mark('footnote', '<w:rStyle w:val="FootnoteReference"/><w:b/><w:color w:val="FF0000"/>') + run(' more')) + p(run('b') + mark('endnote', '<w:sz w:val="40"/><w:vertAlign w:val="superscript"/>'))
  for (const all of [false, true]) {
    const { d, of } = await cleared(body, all)
    expect(of('footnoteReference')).toBe('<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="2"/></w:r>')
    expect(of('>text<')).toBe('<w:r><w:t xml:space="preserve">text</w:t></w:r>')
    if (all) expect(of('endnoteReference')).toBe('<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="2"/></w:r>')
    const raised = (blocks: Block[]) => blocks.flatMap((b) => (b as Paragraph).runs.flatMap((r) => (r.t === 'ref' ? [(r as { s?: RunStyle }).s?.va] : [])))
    expect(raised(d.blocks)).toEqual(['sup', 'sup'])
    const again = await d.reopen()
    expect(raised(again.blocks)).toEqual(['sup', 'sup'])
    again.close()
    d.ed.undo()
    await d.settle()
    expect(raised(d.blocks)).toEqual(['sup', 'sup'])
    const undone = await d.xml()
    expect(undone).toContain('<w:rStyle w:val="FootnoteReference"/><w:b/><w:color w:val="FF0000"/></w:rPr><w:footnoteReference')
    expect(undone).toContain('<w:sz w:val="40"/><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference')
    d.close()
  }
})

test('Clear formatting: a note with a mark of its own, and a reference to a note, stay raised; Wingdings characters keep their font', async () => {
  const mark = '<w:rStyle w:val="FootnoteReference"/>'
  const own = `<w:r><w:rPr>${mark}</w:rPr><w:footnoteReference w:id="2" w:customMarkFollows="1"/></w:r>${run('*', `${mark}<w:b/>`)}`
  const fld = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`
  const ref = `${fld('begin')}<w:r><w:instrText xml:space="preserve"> NOTEREF _Ref1 \\f \\h </w:instrText></w:r>${fld('separate')}${run('7', `${mark}<w:b/>`)}${fld('end')}`
  const { d, of } = await cleared(p(run('a', LOUD) + own + run('b', LOUD) + ref) + p(run('\uF0FC', '<w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/><w:b/>') + run('c', '<w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/>')), true)
  for (const x of ['>*<', '>7<']) expect(of(x)).toContain('<w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>')
  expect(of('\uF0FC')).toContain('<w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/></w:rPr>')
  for (const x of ['>a<', '>b<', '>c<']) expect(of(x)).toBe(`<w:r><w:t xml:space="preserve">${x[1]}</w:t></w:r>`)
  d.close()
})

test('Clear formatting takes no text out of sight and brings none back: a style that hides, or shows what its paragraph hides', async () => {
  const styles = NOTES.styles + '<w:style w:type="paragraph" w:styleId="Veiled"><w:name w:val="Veiled"/><w:rPr><w:vanish/></w:rPr></w:style>'
  const d = await open(p(run('seen', LOUD) + run('hid', '<w:rStyle w:val="Hidden"/><w:b/>')) + p(run('shown', '<w:rStyle w:val="Hidden"/><w:b/>'), '<w:pStyle w:val="Veiled"/>') + para('End'), { ...NOTES, styles })
  const seen = () => d.blocks.map((b) => (b as Paragraph).runs.map((r) => (r as { text?: string }).text ?? '').join(''))
  const was = seen()
  expect(was[0]).toBe('seen')
  await clear(d, '0', 0, '2', 3)
  expect(seen()).toEqual(was)
  const again = await d.reopen()
  expect(again.blocks.map((b) => (b as Paragraph).runs.map((r) => (r as { text?: string }).text ?? '').join(''))).toEqual(was)
  expect((await d.xml()).match(/w:val="Hidden"/g)?.length).toBe(2)
  d.close(), again.close()
})

const PROMPT = '<w:rStyle w:val="Platzhaltertext"/>'
const control = (inner: string, pr = '<w:showingPlcHdr/>') => `<w:sdt><w:sdtPr><w:id w:val="7"/>${pr}<w:text/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`

test('Clear formatting leaves the prompt of a content control as it is: in the line, around the paragraph, a part of it, in a cell; not an answer', async () => {
  const inLine = p(run('Name: ', '<w:b/>') + control(run('Click ', PROMPT) + run('here', PROMPT)))
  const around = control(p(run('Click here', PROMPT)))
  for (const [body, all] of [[inLine, false], [inLine, true], [around + para('x'), false], [around + para('x'), true]] as const) {
    const { d, xml } = await cleared(body, all)
    expect(xml.match(/Platzhaltertext/g)?.length).toBe(1)
    expect(xml).toContain('<w:showingPlcHdr/>')
    expect(xml).not.toContain('<w:b/>')
    expect(look(d.blocks[0], (d.blocks[0] as Paragraph).runs.length - 1)[3]).toBe('#808080')
    d.close()
  }
  // (a part of it)
  const d = await open(around + para('x'), NOTES)
  await clear(d, '0', 0, '0', 5)
  expect((await d.xml()).replace(/<[^>]+>/g, '')).toContain('Click here')
  expect(await d.xml()).toMatch(/<w:rStyle w:val="Platzhaltertext"\/><\/w:rPr><w:t[^>]*>Click/)
  // (a format set on it afterwards is written)
  d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 10 } }
  d.ed.toggle('b')
  await d.settle()
  expect(await d.xml()).toMatch(/<w:rStyle w:val="Platzhaltertext"\/><w:b\/>/)
  // (written over: it is an answer)
  opInsert(d.ed, { a: { pa: '0', o: 0 }, f: { pa: '0', o: 10 } }, 'Ann')
  await d.settle()
  await clear(d, '0', 0, '0', 3)
  expect(await d.xml()).not.toContain('Platzhaltertext')
  d.close()
  // (the style on text that is no prompt goes)
  const plain = await cleared(p(run('grey', PROMPT) + control(run('answer', PROMPT), '')), false)
  expect(plain.xml).not.toContain('Platzhaltertext')
  plain.d.close()
  const cell = await cleared(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${around}${para('t')}</w:tc></w:tr></w:tbl>${para('x')}`, true)
  expect(cell.xml).toContain('Platzhaltertext')
  cell.d.close()
})

test('Clear formatting: an equation keeps its font; text hidden by its style stays hidden', async () => {
  const eq = '<m:oMath><m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:b/><w:color w:val="FF0000"/></w:rPr><m:t>x</m:t></m:r></m:oMath>'
  const { d, xml, of } = await cleared(p(run('a', '<w:b/>') + eq + run('secret', '<w:rStyle w:val="Hidden"/>') + run('b', '<w:b/>')), false)
  expect(of('<m:t>')).toBe('<m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t>x</m:t></m:r>')
  expect(xml).toMatch(/<w:rStyle w:val="Hidden"\/><\/w:rPr><w:t[^>]*>secret/)
  expect(xml).not.toContain('<w:b/>')
  const again = await d.reopen()
  expect(textOf(again.blocks[0])).not.toContain('secret')
  d.close(), again.close()
})

const LIST = listParts('<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>', '<w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2)"/>')
const item = (t: string, l = 0) => para(t, `<w:numPr><w:ilvl w:val="${l}"/><w:numId w:val="1"/></w:numPr>`)
const marks = (blocks: Block[]) => blocks.map((b) => (b.t === 'p' ? `${b.marker?.text ?? '-'} ${textOf(b)}` : b.t))
const restart = async (d: Awaited<ReturnType<typeof open>>, pa: string) => {
  d.ed.input.lastSel = caret(pa)
  d.ed.restartList()
  await d.settle()
}

test('Restart at 1: the item is 1, those after it count on, also after an Enter and in the file saved; Undo takes it back', async () => {
  const d = await open(item('a') + item('b') + para('text') + item('c') + item('d'), LIST)
  await restart(d, '3')
  expect(marks(d.blocks)).toEqual(['1. a', '2. b', '- text', '1. c', '2. d'])
  opEnter(d.ed, caret('3', 1))
  await d.settle()
  opInsert(d.ed, caret('4', 0), 'new')
  await d.settle()
  const want = ['1. a', '2. b', '- text', '1. c', '2. new', '3. d']
  expect(marks(d.blocks)).toEqual(want)
  const again = await d.reopen()
  expect(marks(again.blocks)).toEqual(want)
  // (an item that is 1 has nothing to restart)
  expect([0, 2, 3, 4].map((i) => again.ed.restartable(caret(String(i))))).toEqual([undefined, undefined, undefined, '4'])
  again.close()
  for (let i = 0; i < 3; i++) d.ed.undo()
  await d.settle()
  expect(marks(d.blocks)).toEqual(['1. a', '2. b', '- text', '3. c', '4. d'])
  d.close()
})

test('Restart at 1 in a list made here, twice, and on a deeper level', async () => {
  const d = await open(['a', 'b', 'c', 'd', 'e'].map((t) => para(t)).join(''))
  d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '4', o: 1 } }
  d.ed.toggleList('number')
  await d.settle()
  await restart(d, '1')
  await restart(d, '3')
  expect(marks(d.blocks)).toEqual(['1. a', '1. b', '2. c', '1. d', '2. e'])
  const again = await d.reopen()
  expect(marks(again.blocks)).toEqual(['1. a', '1. b', '2. c', '1. d', '2. e'])
  // (a bulleted list made afterwards is one of its own)
  await restart(again, '4')
  again.ed.input.lastSel = caret('0')
  again.ed.toggleList('bullet')
  await again.settle()
  expect(marks(again.blocks)).toEqual(['• a', '1. b', '2. c', '1. d', '1. e'])
  d.close(), again.close()
  const deep = await open(item('a') + item('b', 1) + item('c', 1) + item('d'), LIST)
  await restart(deep, '2')
  expect(marks(deep.blocks)).toEqual(['1. a', 'a) b', 'a) c', '2. d'])
  deep.close()
})

test('Restart at 1 moves the items after it to the new list: it holds without its first item, and in a list with a start of its own', async () => {
  // (five items, the third restarted and deleted)
  const d = await open(['a', 'b', 'c', 'd', 'e'].map((t) => item(t)).join(''), LIST)
  await restart(d, '2')
  expect(marks(d.blocks)).toEqual(['1. a', '2. b', '1. c', '2. d', '3. e'])
  d.ed.replaceBlocks(2, 1, [], caret('2'))
  await d.settle()
  expect(marks(d.blocks)).toEqual(['1. a', '2. b', '1. d', '2. e'])
  const again = await d.reopen()
  expect(marks(again.blocks)).toEqual(['1. a', '2. b', '1. d', '2. e'])
  again.close()
  // (one step each)
  d.ed.undo()
  d.ed.undo()
  await d.settle()
  expect(marks(d.blocks)).toEqual(['1. a', '2. b', '3. c', '4. d', '5. e'])
  expect([...(await d.xml()).matchAll(/<w:numId w:val="(\d+)"/g)].map((m) => m[1]).join('')).toBe('11111')
  d.ed.redo()
  await d.settle()
  expect(marks(d.blocks)).toEqual(['1. a', '2. b', '1. c', '2. d', '3. e'])
  d.close()
})

const FROM3 = { ...LIST, files: Object.fromEntries(Object.entries(LIST.files!).map(([k, v]) => [k, String(v).replace(/(<w:num w:numId="1">.*?)<\/w:num>/, '$1<w:lvlOverride w:ilvl="0"><w:startOverride w:val="3"/></w:lvlOverride></w:num>')])) }

test('Restart at 1 in a list that starts at 3: its first item, one in the middle, one on a deeper level, items in a table', async () => {
  const body = item('a') + item('b') + item('x', 1) + item('y', 1) + para('text') + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${item('c')}</w:tc></w:tr></w:tbl>` + item('d')
  const cell = (blocks: Block[]) => marks(blocks.flatMap((b) => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks)) : [b])))
  for (const [pa, want] of [
    ['0', ['1. a', '2. b', 'a) x', 'b) y', '- text', '3. c', '4. d']],
    ['1', ['3. a', '1. b', 'a) x', 'b) y', '- text', '2. c', '3. d']],
    ['3', ['3. a', '4. b', 'a) x', 'a) y', '- text', '5. c', '6. d']],
    ['5.0.0.0', ['3. a', '4. b', 'a) x', 'b) y', '- text', '1. c', '2. d']],
  ] as const) {
    const d = await open(body, FROM3)
    expect(cell(d.blocks)).toEqual(['3. a', '4. b', 'a) x', 'b) y', '- text', '5. c', '6. d'])
    await restart(d, pa)
    expect(cell(d.blocks)).toEqual([...want])
    const again = await d.reopen()
    expect(cell(again.blocks)).toEqual([...want])
    d.ed.undo()
    await d.settle()
    expect(cell(d.blocks)).toEqual(['3. a', '4. b', 'a) x', 'b) y', '- text', '5. c', '6. d'])
    d.close(), again.close()
  }
})

test('Restart at 1 in a Markdown file with text between two parts of a list: the second part is 1, 2, in the file too', async () => {
  const md = '3. a\n4. b\n\ntext\n\n5. c\n6. d\n'
  const d = await load(new File([md], 'a.md'))
  await restart(d, '3')
  expect(marks(d.blocks)).toEqual(['3. a', '4. b', '- text', '1. c', '2. d'])
  expect(saveMarkdown(md, d.st.blocks, new Map()).text).toBe('3. a\n4. b\n\ntext\n\n1. c\n2. d\n')
  d.close()
})

test('Restart at 1 before and after another restart, and after the list was switched off and on', async () => {
  const d = await open(['a', 'b', 'c', 'd', 'e', 'f'].map((t) => item(t)).join(''), LIST)
  await restart(d, '4')
  await restart(d, '1')
  expect(marks(d.blocks)).toEqual(['1. a', '1. b', '2. c', '3. d', '1. e', '2. f'])
  await restart(d, '2')
  // (the item before it is gone: the one restarted twice)
  d.ed.replaceBlocks(2, 1, [], caret('2'))
  await d.settle()
  expect(marks(d.blocks)).toEqual(['1. a', '1. b', '1. d', '1. e', '2. f'])
  d.ed.input.lastSel = caret('1')
  d.ed.toggleList('number')
  await d.settle()
  d.ed.toggleList('number')
  await d.settle()
  expect(marks(d.blocks)).toEqual(['1. a', '2. b', '1. d', '1. e', '2. f'])
  d.close()
})

test('in a room: an item added to the list while another restarts it', async () => {
  for (const [parts, first] of [[LIST, 1], [FROM3, 3]] as const)
    for (const from of parts === LIST ? [1] : [0, 1])
      for (const at of [0, 1, 2, 3])
        for (const who of [0, 1]) {
          const { a, b, shows } = await docxRoom(item('a') + item('b') + item('c') + item('d'), (x) => marks(x), { styles: STYLES, ...parts })
          const [x, y] = who ? [b, a] : [a, b]
          x.ed.input.lastSel = caret(String(from))
          x.ed.restartList()
          opEnter(y.ed, caret(String(at), 1))
          opInsert(y.ed, caret(String(at + 1)), 'new')
          const texts = ['a', 'b', 'c', 'd']
          texts.splice(at + 1, 0, 'new')
          let n = first - 1
          const want = texts.map((t) => `${(n = t === 'abcd'[from] ? 1 : n + 1)}. ${t}`)
          expect([from, at, who, await shows()]).toEqual([from, at, who, want])
        }
})

test('in a room: both see the same, also when each restarts another item at once', async () => {
  const { a, b, shows } = await docxRoom(item('a') + item('b') + item('c') + item('d') + p(run('loud', LOUD)), (x) => [...marks(x), look(x[4])], { styles: STYLES, ...LIST })
  a.ed.input.lastSel = caret('1')
  a.ed.restartList()
  b.ed.input.lastSel = caret('3')
  b.ed.restartList()
  expect(((await shows()) as unknown[]).slice(0, 4)).toEqual(['1. a', '1. b', '2. c', '1. d'])
  b.ed.input.lastSel = { a: { pa: '4', o: 0 }, f: { pa: '4', o: 4 } }
  b.ed.clearFormat()
  expect(((await shows()) as unknown[])[5]).toEqual(['Georgia', 11, false, undefined, []])
})

test('Enter at the start of a table that opens the document puts a paragraph above it (as before)', async () => {
  const d = await open(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${para('cell')}</w:tc></w:tr></w:tbl>${para('x')}`)
  opEnter(d.ed, caret('0.0.0.0'))
  opInsert(d.ed, caret('0'), 'Title')
  await d.settle()
  expect(marks(d.blocks)).toEqual(['- Title', 'tbl', '- x'])
  d.close()
})

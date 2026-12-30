/** what a paste of the editor's own copy saves: fields and notes whole, also while changes are tracked */
import { expect, test } from 'bun:test'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { Clipboard } from '../src/react/docx/own-clipboard'
import { readOwnPara } from '../src/core/docx/own-para'
import { opEnter } from '../src/react/edit/input'
import { bareDocx, para, wordPart, type DocxParts } from './docx-builder'
import { problems } from './docx-valid'

const chr = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
const FIELD = `${chr('begin')}<w:r><w:instrText xml:space="preserve"> PAGEREF x </w:instrText></w:r>${chr('separate')}<w:r><w:t>12</w:t></w:r>${chr('end')}`

async function load(body = `<w:p><w:r><w:t xml:space="preserve">see </w:t></w:r>${FIELD}</w:p>${para('')}${para('')}`, parts: DocxParts = NOTES) {
  const client = await DocumentClient.open(await bareDocx(body, parts), { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  return { client, st, ed }
}
const results = (b: Block) => (b as Paragraph).runs.flatMap((r: Inline) => (r.t === 'text' && r.text !== 'see ' ? [[r.text, r.fld?.trim(), r.fn]] : []))
/** copies [a, b) of the first paragraph and pastes it into the paragraph `into` */
function copyInto(d: Awaited<ReturnType<typeof load>>, a: number, b: number, into: string) {
  const data = new Map<string, string>()
  const dt = { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
  d.ed.copy({ a: { pa: '0', o: a }, f: { pa: '0', o: b } }, dt, false)
  d.ed.pasteRich({ a: { pa: into, o: 0 }, f: { pa: into, o: 0 } }, dt)
}
const length = (p: Block) => (p as Paragraph).runs.reduce((n, r) => n + (r.t === 'text' || r.t === 'ref' ? r.text.length : 1), 0)

test('a copied field is another field, and a part of one is text', async () => {
  const d = await load()
  const [was] = results(d.st.blocks[0])
  expect(was.slice(0, 2)).toEqual(['12', 'PAGEREF x'])
  copyInto(d, 0, length(d.st.blocks[0]), '1')
  const [copy] = results(d.st.blocks[1])
  expect(copy.slice(0, 2)).toEqual(['12', 'PAGEREF x'])
  expect(copy[2]).not.toBe(was[2])
  // "see " and the first figure of the result
  const at = (d.st.blocks[0] as Paragraph).runs.findIndex((r) => r.t === 'text' && r.text === '12')
  const before = (d.st.blocks[0] as Paragraph).runs.slice(0, at).reduce((n, r) => n + (r.t === 'text' || r.t === 'ref' ? r.text.length : 1), 0)
  copyInto(d, 0, before + 1, '2')
  expect(results(d.st.blocks[2])).toEqual([['see 1', undefined, undefined]])
  d.client.destroy()
})

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NOTES = {
  files: { 'word/footnotes.xml': wordPart('footnotes', '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>Note.</w:t></w:r></w:p></w:footnote>') },
  rels: `<Relationship Id="rIdF" Type="${R}/footnotes" Target="footnotes.xml"/>`,
  types: '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
}
const DATE = `${chr('begin')}<w:r><w:instrText xml:space="preserve"> DATE </w:instrText></w:r>${chr('separate')}<w:r><w:t>2026</w:t></w:r>${chr('end')}`
const dated = `<w:p><w:r><w:t xml:space="preserve">Date </w:t></w:r>${DATE}</w:p>`
const noted = '<w:p><w:r><w:t>Sales grew</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'

/** the saved body, without prefixes, ids, authors and times */
async function xml(d: Awaited<ReturnType<typeof load>>) {
  const bytes = await d.client.call('save')
  const zip = await ZipArchive.open(new BlobSource(bytes))
  const doc = await zip.text('word/document.xml')
  // (a text box is a story of its own: the writer leaves its text w:t also where the run that holds it is deleted)
  expect(problems(doc.replace(/<w:txbxContent>[^]*?<\/w:txbxContent>/g, ''))).toEqual([])
  return doc.replace(/^.*<w:body>|<w:sectPr[^]*$/g, '').replace(/ xml:space="preserve"| w:(id|author|date)="[^"]*"| w16du:dateUtc="[^"]*"/g, '').replace(/<(\/?)w:/g, '<$1')
}
/** every field has its instruction, and all of one field stands in the same change (or in none) */
function fields(body: string): string[] {
  const out: string[] = []
  const open: { instr: number; change: string }[] = []
  let change = ''
  for (const m of body.matchAll(/<(\/?)(ins|del)\b[^>]*>|<fldChar fldCharType="(begin|separate|end)"|<fldChar w:fldCharType="(begin|separate|end)"|<(?:instrText|delInstrText)>/g)) {
    const type = m[3] ?? m[4]
    if (m[2]) change = m[1] ? '' : m[2]
    else if (type === 'begin') open.push({ instr: 0, change })
    else if (type) {
      const f = open[open.length - 1]
      expect(f.change).toBe(change)
      if (type === 'end') out.push(`${f.instr ? 'whole' : 'no instruction'}${f.change ? ` in ${f.change}` : ''}`), open.pop()
    } else open[open.length - 1].instr++
  }
  return out
}
const idle = async (d: Awaited<ReturnType<typeof load>>) => {
  do await new Promise((r) => setTimeout(r, 2))
  while (d.ed.busy)
}
/** copies or cuts the whole first paragraph, and pastes it after the text of the second */
async function move(d: Awaited<ReturnType<typeof load>>, cut: boolean, edit?: (data: Map<string, string>) => void) {
  const data = new Map<string, string>()
  const dt = { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
  const sel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: length(d.st.blocks[0]) } }
  d.ed.input.lastSel = sel
  d.ed.copy(sel, dt, cut)
  await idle(d)
  edit?.(data)
  const at = { pa: '1', o: length(d.st.blocks[1]) }
  d.ed.input.lastSel = { a: at, f: at }
  d.ed.pasteRich({ a: at, f: at }, dt)
  await idle(d)
}

test('a copied field has its instruction, as the one copied keeps its own', async () => {
  const d = await load(dated + para('Target'))
  await move(d, false)
  expect(fields(await xml(d))).toEqual(['whole', 'whole'])
  d.client.destroy()
})

for (const accept of [true, false])
  test(`a field cut and pasted while changes are tracked is one change there and one here; ${accept ? 'accepted' : 'rejected'}, it is whole`, async () => {
    const d = await load(dated + para('Target'))
    const was = await xml(d)
    d.ed.tracking = true
    await move(d, true)
    expect(fields(await xml(d))).toEqual(['whole in del', 'whole in ins'])
    d.ed.review(accept, true)
    await idle(d)
    const now = await xml(d)
    expect(fields(now)).toEqual(['whole'])
    if (!accept) expect(now).toBe(was)
    d.client.destroy()
  })

for (const accept of [true, false])
  test(`a note cut and pasted while changes are tracked is deleted there and inserted here; ${accept ? 'accepted' : 'rejected'}, it is there once`, async () => {
    const d = await load(noted + para('Target'))
    const was = await xml(d)
    d.ed.tracking = true
    await move(d, true)
    const tracked = await xml(d)
    expect(tracked.match(/<del>.*?<\/del>/)![0]).toContain('footnoteReference')
    expect(tracked.match(/<ins>.*?<\/ins>/)![0]).toContain('footnoteReference')
    d.ed.review(accept, true)
    await idle(d)
    const now = await xml(d)
    expect(now.match(/<footnoteReference/g)!.length).toBe(1)
    if (accept) expect(now).toMatch(/Target.*footnoteReference/)
    else expect(now).toBe(was)
    d.client.destroy()
  })

test('the paragraphs kept for a paste are taken only while the clipboard still says their text', async () => {
  const d = await load(dated + para('Target'))
  await move(d, false, (data) => {
    const token = /data-oe-clip="[a-z\d]+"/.exec(data.get('text/html')!)![0]
    data.set('text/html', `<p ${token}>EDITED ELSEWHERE</p>`)
    data.set('text/plain', 'EDITED ELSEWHERE')
  })
  const body = await xml(d)
  expect(body).toContain('EDITED ELSEWHERE')
  expect(fields(body)).toEqual(['whole'])
  // (line ends as a system may write them are the same text)
  const e = await load(dated + para('Target'))
  await move(e, false, (data) => data.set('text/plain', `${data.get('text/plain')}\r\n`))
  expect(fields(await xml(e))).toEqual(['whole', 'whole'])
  d.client.destroy()
  e.client.destroy()
})

test('a copy of a part of a paragraph beside one with a text box ends where the selection ends', async () => {
  const box = '<w:r><w:pict><v:rect style="width:100pt;height:30pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>inside the box</w:t></w:r></w:p></w:txbxContent></v:textbox></v:rect></w:pict></w:r>'
  // (the part of a field at the end of the selection is its text: with the box's text counted, it would be the field)
  const d = await load(`<w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t xml:space="preserve">two </w:t></w:r>${DATE}${box}</w:p>` + para('Target'))
  const data = new Map<string, string>()
  const dt = { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
  const sel = { a: { pa: '0', o: 0 }, f: { pa: '1', o: length(d.st.blocks[1]) - 4 } }
  d.ed.input.lastSel = sel
  d.ed.copy(sel, dt, false)
  const at = { pa: '2', o: 6 }
  d.ed.input.lastSel = { a: at, f: at }
  d.ed.pasteRich({ a: at, f: at }, dt)
  await idle(d)
  expect(fields(await xml(d))).toEqual(['whole'])
  d.client.destroy()
})

test('a copy older than the fifty kept is pasted from the HTML, as in another document', () => {
  const clips = new Clipboard()
  const written = Array.from({ length: 51 }, (_, i) => clips.keep({ blocks: [], cut: false }, `<p>${i}</p>`, `${i}`))
  expect(clips.find(written[0], '0')).toBeUndefined()
  expect(clips.find(written[1], '1')).toBeDefined()
  expect(clips.find(written[50], '50')).toBeDefined()
  expect(clips.find('<p data-oe-clip="__proto__">x</p>', 'x')).toBeUndefined()
  expect(clips.find('<p data-oe-clip="constructor">x</p>', 'x')).toBeUndefined()
})

test('what another page says of a paragraph is taken only where it can be that', () => {
  for (const bad of ['', 'x', '[1]', '"s"', 'null', `{"style":"${'a'.repeat(2000)}"}`]) expect(readOwnPara(bad) ?? {}).toEqual({})
  expect(readOwnPara('{"style":7,"align":"nowhere","indL":1e9,"rtl":"yes","__proto__":{"indL":5},"more":1}')).toEqual({})
  expect(readOwnPara('{"align":"center","indL":36,"rtl":true,"style":"constructor"}')).toEqual({ align: 'center', indL: 36, rtl: true, style: 'constructor' })
})

const BOX = '<w:r><w:pict><v:rect style="width:100pt;height:30pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>inside the box</w:t></w:r></w:p></w:txbxContent></v:textbox></v:rect></w:pict></w:r>'
const PAGE = `${chr('begin')}<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>${chr('separate')}<w:r><w:t>1</w:t></w:r>${chr('end')}`
const kinds = [
  ['text box', BOX],
  ['shape', '<w:r><w:pict><v:rect style="width:100pt;height:30pt"/></w:pict></w:r>'],
  ['page number field', PAGE],
  ['symbol', '<w:r><w:sym w:font="Wingdings" w:char="F0E0"/></w:r>'],
] as const

/** drags the whole first paragraph to the end of the second */
async function drag(d: Awaited<ReturnType<typeof load>>) {
  const own = globalThis.DataTransfer
  globalThis.DataTransfer = class {
    files = []
    private data = new Map<string, string>()
    setData = (t: string, v: string) => void this.data.set(t, v)
    getData = (t: string) => this.data.get(t) ?? ''
  } as unknown as typeof DataTransfer
  const src = { a: { pa: '0', o: 0 }, f: { pa: '0', o: length(d.st.blocks[0]) } }
  d.ed.input.lastSel = src
  ;(d.ed.input as unknown as { move(s: typeof src, to: { pa: string; o: number }, copy: boolean): void }).move(src, { pa: '1', o: length(d.st.blocks[1]) }, false)
  globalThis.DataTransfer = own
  await idle(d)
}

for (const [name, run] of kinds)
  for (const [how, take] of [['cut', (d: Awaited<ReturnType<typeof load>>) => move(d, true)], ['drag', drag]] as const)
    test(`a ${name} taken by a ${how} while changes are tracked is back where it was when rejected`, async () => {
      const d = await load(`<w:p><w:r><w:t xml:space="preserve">with </w:t></w:r>${run}</w:p>` + para('Target'))
      const was = await xml(d)
      d.ed.tracking = true
      await take(d)
      expect((await xml(d)).match(/<del>.*?<\/del>/g)).not.toBeNull()
      d.ed.review(false, true)
      await idle(d)
      expect(await xml(d)).toBe(was)
      d.client.destroy()
    })

async function file(d: Awaited<ReturnType<typeof load>>, kind: 'footnote' | 'endnote') {
  const bytes = await d.client.call('save')
  const zip = await ZipArchive.open(new BlobSource(bytes))
  const doc = await zip.text('word/document.xml')
  const notes = await zip.text(`word/${kind}s.xml`)
  return {
    bytes,
    refs: [...doc.matchAll(new RegExp(`<w:${kind}Reference w:id="(\\d+)"`, 'g'))].map((m) => m[1]),
    notes: [...notes.matchAll(new RegExp(`<w:${kind} w:id="(\\d+)"[^]*?</w:${kind}>`, 'g'))].map((m) => [m[1], m[0].replace(/<[^>]*>/g, '')]),
  }
}
const reopen = async (bytes: Blob) => {
  const client = await DocumentClient.open(bytes, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  return { client, st, ed }
}
const END: DocxParts = {
  files: { 'word/endnotes.xml': wordPart('endnotes', NOTES.files['word/footnotes.xml'].replace(/^[^]*?(?=<w:footnote )|<\/w:footnotes>[^]*$/g, '').replace(/footnote/g, 'endnote')) },
  rels: `<Relationship Id="rIdE" Type="${R}/endnotes" Target="endnotes.xml"/>`,
  types: '<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>',
}

for (const [kind, parts] of [['footnote', NOTES], ['endnote', END]] as const)
  for (const accept of [true, false])
    test(`a ${kind} moved and not yet decided is saved as two notes; read again and ${accept ? 'accepted' : 'rejected'}, one`, async () => {
      const d = await load(noted.replace('footnote', kind) + para('Target'), parts)
      d.ed.tracking = true
      await move(d, true)
      const saved = await file(d, kind)
      expect(saved.refs).toHaveLength(2)
      expect(new Set(saved.refs).size).toBe(2)
      const text = (id: string) => saved.notes.find((n) => n[0] === id)?.[1]
      expect(saved.refs.map(text)).toEqual(['Note.', 'Note.'])
      // (the same however often it is saved)
      expect((await file(d, kind)).refs).toEqual(saved.refs)
      const e = await reopen(saved.bytes)
      e.ed.review(accept, true)
      await idle(e)
      const after = await file(e, kind)
      expect(after.refs).toHaveLength(1)
      expect(after.notes.filter((n) => Number(n[0]) > 0)).toEqual([[after.refs[0], 'Note.']])
      d.client.destroy()
      e.client.destroy()
    })

test('a file with two references to one note stays so, saved as it is or edited elsewhere', async () => {
  const d = await load(noted + noted + para('Target'))
  expect((await file(d, 'footnote')).refs).toEqual(['1', '1'])
  d.ed.input.lastSel = { a: { pa: '2', o: 0 }, f: { pa: '2', o: 0 } }
  d.ed.tracking = true
  d.ed.pasteRich(d.ed.input.lastSel, { files: [], getData: (t: string) => (t === 'text/plain' ? 'typed ' : '') } as unknown as DataTransfer)
  await idle(d)
  const now = await file(d, 'footnote')
  expect(now.refs).toEqual(['1', '1'])
  expect(now.notes.filter((n) => Number(n[0]) > 0)).toHaveLength(1)
  d.client.destroy()
})

test('a drag whose target is lost leaves nothing to undo or redo', async () => {
  const d = await load(para('dragged words') + para('Target'))
  const was = await xml(d)
  d.ed.find = () => undefined
  await drag(d)
  expect(await xml(d)).toBe(was)
  d.ed.redo()
  await idle(d)
  expect(await xml(d)).toBe(was)
  d.client.destroy()
})

test('a copied table keeps its lines when it is changed after the paste', async () => {
  const cell = (x: string) => `<w:tc><w:tcPr><w:tcBorders><w:top w:val="single" w:sz="12" w:color="FF0000"/></w:tcBorders></w:tcPr>${para(x)}</w:tc>`
  const d = await load(`${para('one')}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell('a')}</w:tr><w:tr>${cell('b')}</w:tr></w:tbl>${para('two')}${para('here')}`)
  const data = new Map<string, string>()
  const dt = { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
  d.ed.copy({ a: { pa: '0', o: 0 }, f: { pa: '2', o: 3 } }, dt, false)
  const at = { a: { pa: '3', o: 0 }, f: { pa: '3', o: 0 } }
  d.ed.input.lastSel = at
  d.ed.pasteRich(at, dt)
  const lines = async () => (await xml(d)).split('<tbl>')[2].match(/<top w:val="single" w:sz="12"/g)?.length
  expect(await lines()).toBe(2)
  const inside = { a: { pa: '4.1.0.0', o: 1 }, f: { pa: '4.1.0.0', o: 1 } }
  d.ed.input.lastSel = inside
  opEnter(d.ed, inside)
  expect(await lines()).toBe(2)
  d.client.destroy()
})

test('two tables, one right after the other, are pasted at the top of a document and are in its file', async () => {
  const tbl = (x: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${para(x)}</w:tc></w:tr></w:tbl>`
  const d = await load(para('top') + tbl('a') + tbl('b') + para('end'))
  const data = new Map<string, string>()
  const dt = { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
  d.ed.copy({ a: { pa: '1.0.0.0', o: 0 }, f: { pa: '3', o: 1 } }, dt, false)
  const at = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
  d.ed.input.lastSel = at
  d.ed.pasteRich(at, dt)
  await idle(d)
  expect((await xml(d)).match(/<tbl>|<t[ >][^<]*/g)?.map((t) => t.replace(/<t(bl)?(>| [^>]*>)/, (_, b) => (b ? '#' : '')))).toEqual(['#', 'a', '#', 'b', 'etop', '#', 'a', '#', 'b', 'end'])
  d.client.destroy()
})

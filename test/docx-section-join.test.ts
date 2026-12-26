/**
 * The section breaks of a saved .docx are the ones the editor shows, in the same places, with the page setup and the
 * headers and footers they had, whatever became of the paragraphs that ended the sections (#141).
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { paraSpec } from '../src/core/docx/spec'
import type { Block, Paragraph, SectionBreak } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para, table, wordPart, type DocxParts } from './docx-builder'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
/** a header of its own (`rH1`, `rH2`) for each section that names one */
const HEADERS: DocxParts = {
  files: { 'word/header1.xml': wordPart('hdr', para('First header')), 'word/header2.xml': wordPart('hdr', para('Second header')) },
  rels: [1, 2].map((n) => `<Relationship Id="rH${n}" Type="${REL}/header" Target="header${n}.xml"/>`).join(''),
  types: [1, 2].map((n) => `<Override PartName="/word/header${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`).join(''),
}
/** the properties of a section: a page `w` twips wide tells one from another */
const sect = (w: number, more = '', type = 'nextPage') =>
  `<w:sectPr>${more}<w:type w:val="${type}"/><w:pgSz w:w="${w}" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`
const header = (n: number) => `<w:headerReference w:type="default" r:id="rH${n}"/>`
const A = sect(10000, header(1))
const B = sect(11000, header(2), 'continuous')
const BREAK = '<w:r><w:br w:type="page"/></w:r>'
/** a paragraph with a page break between two texts */
const cut = (a: string, b: string, ppr = '') => para(a, ppr).replace('</w:p>', `${BREAK}<w:r><w:t>${b}</w:t></w:r></w:p>`)
/** in a content control */
const control = (xml: string) => `<w:sdt><w:sdtPr><w:tag w:val="c"/></w:sdtPr><w:sdtContent>${xml}</w:sdtContent></w:sdt>`

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}
type E = Awaited<ReturnType<typeof load>>
const settle = async (x: E) => {
  while (x.ed.busy) await Bun.sleep(0)
}

const said = (b: Block): string => {
  if (b.t === 'p') return (b.pb ? '^' : '') + runsText(b.runs as RRun[])
  if (b.t === 'tbl') return `[${b.rows.map((r) => r.cells.map((c) => c.blocks.map(said).join('/')).join('|')).join(';')}]`
  return `§${b.page.w * 20}`
}
/** what the editor shows, block by block: a break as § and the width of the section it ends */
const shows = (x: E) => x.st.blocks.map(said)
/** all a section break of the model says of the section it ends (`from`: only where it is kept) */
const breaks = (x: E) => x.st.blocks.filter((b): b is SectionBreak => b.t === 'sect').map(({ page, kind, sx }) => ({ page, kind, sx }))
const body = async (file: Blob) => new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(file))).bytes('word/document.xml'))
const sects = (xml: string) => xml.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g) ?? []

/** saves, twice: the file opens as what the editor shows, breaks included */
async function same(x: E) {
  await settle(x)
  const file = await x.client.call('save')
  const xml = await body(file)
  expect(await body(await x.client.call('save'))).toBe(xml)
  const again = await load(file)
  try {
    expect(shows(again)).toEqual(shows(x))
    expect(breaks(again)).toEqual(breaks(x))
  } finally {
    again.client.destroy()
  }
  return xml
}

const at = (a: number | string, o: number, f = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(f), o: p } })
const paste = (x: E, sel: Sel, html: string) => x.ed.pasteRich(sel, { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)

const doc = () => bareDocx(para('One') + para('Two', A) + para('Three') + para('Four', B) + para('Five'), HEADERS)
/** steps on the model, one after another; `done`: what the editor shows after them */
interface Case {
  name: string
  src?: () => Promise<Blob>
  steps: ((x: E) => void)[]
  done: string[]
}
const TAIL = ['Three', 'Four', '§11000', 'Five']
const CASES: Case[] = [
  { name: 'a selection from one paragraph into the one that ends a section, deleted', steps: [(x) => opDelete(x.ed, at(0, 1, 1, 1))], done: ['Owo', '§10000', ...TAIL] },
  { name: 'Backspace at the start of the paragraph that ends a section', steps: [(x) => opBackspace(x.ed, at(1, 0))], done: ['OneTwo', '§10000', ...TAIL] },
  { name: 'Delete at the end of the one before it', steps: [(x) => opDeleteForward(x.ed, at(0, 3))], done: ['OneTwo', '§10000', ...TAIL] },
  { name: 'the paragraph with the break deleted whole', steps: [(x) => opDelete(x.ed, at(0, 3, 1, 3))], done: ['One', '§10000', ...TAIL] },
  { name: 'the joined paragraph split again', steps: [(x) => opBackspace(x.ed, at(1, 0)), (x) => opEnter(x.ed, at(0, 4))], done: ['OneT', 'wo', '§10000', ...TAIL] },
  { name: 'split and joined again', steps: [(x) => opBackspace(x.ed, at(1, 0)), (x) => opEnter(x.ed, at(0, 4)), (x) => opBackspace(x.ed, at(1, 0))], done: ['OneTwo', '§10000', ...TAIL] },
  { name: 'the first half of a split joined to the paragraph before', steps: [(x) => opEnter(x.ed, at(1, 1)), (x) => opBackspace(x.ed, at(1, 0))], done: ['OneT', 'wo', '§10000', ...TAIL] },
  { name: 'lines pasted over the join', steps: [(x) => opInsert(x.ed, at(0, 1, 1, 1), 'x\ny\nz')], done: ['Ox', 'y', 'zwo', '§10000', ...TAIL] },
  { name: 'a paragraph taking the text of the next section', steps: [(x) => opDelete(x.ed, at(1, 1, 3, 2))], done: ['One', 'Tree', '§10000', 'Four', '§11000', 'Five'] },
  { name: 'a deletion over a break, up to a paragraph that ends a section too', steps: [(x) => opDelete(x.ed, at(1, 1, 4, 1))], done: ['One', 'Tour', '§10000', '', '§11000', 'Five'] },
  { name: 'a deletion over two breaks', steps: [(x) => opDelete(x.ed, at(0, 1, 6, 1))], done: ['Oive', '§10000', '', '§11000'] },
  {
    name: 'typing in the paragraph a deletion left for the second break, and splitting it',
    steps: [(x) => opDelete(x.ed, at(0, 1, 6, 1)), (x) => opInsert(x.ed, at(2, 0), 'new'), (x) => opEnter(x.ed, at(2, 1))],
    done: ['Oive', '§10000', 'n', 'ew', '§11000'],
  },
  {
    name: 'a paragraph with a page break in it that ends a section, split after the page break',
    src: () => bareDocx(para('One') + cut('Two', 'Too', A) + para('Three')),
    steps: [(x) => opEnter(x.ed, at(2, 1))],
    done: ['One', 'Two', '^T', 'oo', '§10000', 'Three'],
  },
  {
    name: 'the same one joined to the paragraph before it, then split after the page break',
    src: () => bareDocx(para('One') + cut('Two', 'Too', A) + para('Three')),
    steps: [(x) => opBackspace(x.ed, at(1, 0)), (x) => opEnter(x.ed, at(1, 1))],
    done: ['OneTwo', '^T', 'oo', '§10000', 'Three'],
  },
  {
    name: 'a table in between',
    src: () => bareDocx(para('One') + table([['a']]) + para('Two', A) + para('Three')),
    steps: [(x) => opDelete(x.ed, at(0, 1, 2, 1))],
    done: ['Owo', '§10000', 'Three'],
  },
  {
    name: 'paragraphs with a page break in the middle, one of them left for its section break',
    src: () => bareDocx(para('One') + para('Two', A) + cut('Three', 'Tee') + cut('Four', 'Too', B) + para('Five'), HEADERS),
    steps: [(x) => opDelete(x.ed, at(0, 1, 8, 1))],
    done: ['Oive', '§10000', '', '§11000'],
  },
  {
    name: 'a paragraph with a page break in the middle joined to the one after the break',
    src: () => bareDocx(cut('One', 'Oo', A) + para('Two', B) + para('Three'), HEADERS),
    steps: [(x) => opDelete(x.ed, at(0, 1, 3, 1))],
    done: ['Owo', '§10000', '', '§11000', 'Three'],
  },
  {
    name: 'what follows a page break joined with its paragraph to the one before, then left for its section break',
    src: () => bareDocx(para('One') + para('Two', A) + para('Three') + cut('Four', 'Too', B) + para('Five'), HEADERS),
    steps: [(x) => opBackspace(x.ed, at(4, 0)), (x) => opDelete(x.ed, at(0, 1, 6, 1))],
    done: ['Oive', '§10000', '', '§11000'],
  },
  {
    name: 'a paragraph in a content control left for its section break, others around it gone',
    src: () => bareDocx(para('One') + para('Two', A) + para('Three') + control(para('Four', B)) + para('Five'), HEADERS),
    steps: [(x) => opDelete(x.ed, at(0, 1, 6, 1))],
    done: ['Oive', '§10000', '', '§11000'],
  },
  {
    name: 'a paragraph split in a content control, the first half gone with what is before the control',
    src: () => bareDocx(para('One') + para('Two', A) + control(para('Four', B)) + para('Five'), HEADERS),
    steps: [(x) => opEnter(x.ed, at(3, 2)), (x) => opDelete(x.ed, at(0, 1, 3, 1))],
    done: ['Oo', '§10000', 'ur', '§11000', 'Five'],
  },
  {
    name: 'a content control and a bookmark between the joined paragraphs',
    src: () => bareDocx(control(para('One')) + '<w:bookmarkStart w:id="1" w:name="b"/>' + para('Two', A) + '<w:bookmarkEnd w:id="1"/>' + para('Three'), HEADERS),
    steps: [(x) => opBackspace(x.ed, at(1, 0))],
    done: ['OneTwo', '§10000', 'Three'],
  },
  {
    name: 'a table put after the paragraph that ends a section',
    steps: [
      (x) => {
        ;(x.ed.input as { sel: () => Sel | null }).sel = () => at(1, 3)
        x.ed.insertTable(1, 1)
      },
    ],
    done: ['One', 'Two', '[]', '', '§10000', ...TAIL],
  },
  {
    name: 'the first paragraph in a content control',
    src: () => bareDocx(`<w:sdt><w:sdtPr><w:tag w:val="c"/></w:sdtPr><w:sdtContent>${para('In') + para('One')}</w:sdtContent></w:sdt>` + para('Two', A) + para('Three')),
    steps: [(x) => opBackspace(x.ed, at(2, 0))],
    done: ['In', 'OneTwo', '§10000', 'Three'],
  },
]

/** what a paragraph written anew from the editor's model would lose or have otherwise */
const ins = '<w:ins w:id="7" w:author="Ann" w:date="2024-01-02T03:04:05Z">'
const KEPT: [string, string][] = [
  ['a tracked deletion of a page number', `<w:del w:id="7" w:author="Ann"><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:delInstrText> PAGE </w:delInstrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:delText>1</w:delText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:del>`],
  ['a tracked insertion of a page number', `${ins}<w:r><w:rPr><w:b/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:ins>`],
  ['tracked text with its look', `${ins}<w:r w:rsidR="00AB12CD"><w:rPr><w:i/><w:rPrChange w:id="8" w:author="Bob"><w:rPr/></w:rPrChange></w:rPr><w:t>new</w:t></w:r></w:ins>`],
  ['bookmarks', '<w:bookmarkStart w:id="3" w:name="here"/><w:r><w:t>b</w:t></w:r><w:bookmarkEnd w:id="3"/><w:bookmarkStart w:id="4" w:name="there"/><w:bookmarkEnd w:id="4"/>'],
  ['a comment', '<w:commentRangeStart w:id="0"/><w:r><w:t>c</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r>'],
  ['elements the editor does not know', '<x:odd xmlns:x="urn:x" x:a="1"><x:in/></x:odd><w:proofErr w:type="spellStart"/><w:r><w:t>t</w:t><w:lastRenderedPageBreak/><w:noBreakHyphen/></w:r><w:proofErr w:type="spellEnd"/>'],
  ['runs that look alike', '<w:r w:rsidR="00000001"><w:t>a</w:t></w:r><w:r w:rsidR="00000002"><w:t>b</w:t></w:r>'],
]
/** the paragraph with `inner` in it that ends a section, or (no `sect`) the same without its break */
const rich = (inner: string, sect = '') =>
  `<w:p w:rsidR="00C0FFEE" w:rsidRDefault="00C0FFEE"><w:pPr><w:jc w:val="center"/>${sect}<w:pPrChange w:id="9" w:author="Ann"><w:pPr/></w:pPrChange></w:pPr><w:r><w:t>Two</w:t></w:r>${inner}</w:p>`
const putTable = (x: E, i: number) => {
  ;(x.ed.input as { sel: () => Sel | null }).sel = () => at(i, 0)
  x.ed.insertTable(1, 1)
  delete (x.ed.input as { sel?: () => Sel | null }).sel
}
const COMMENT: DocxParts = {
  files: { ...HEADERS.files, 'word/comments.xml': wordPart('comments', '<w:comment w:id="0" w:author="Ann"><w:p><w:r><w:t>Why?</w:t></w:r></w:p></w:comment>') },
  rels: `${HEADERS.rels}<Relationship Id="rC" Type="${REL}/comments" Target="comments.xml"/>`,
  types: `${HEADERS.types}<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>`,
}

describe('section breaks of joined paragraphs', () => {
  for (const { name, src = doc, steps, done } of CASES)
    for (const waits of [true, false])
      test(`${name}: the file has the breaks the editor shows${waits ? '' : ' (steps made before the worker answers)'}`, async () => {
        const file = await src()
        const x = await load(file)
        const pause = async () => (waits ? void (await same(x)) : undefined)
        const was = shows(x)
        await pause()
        for (const step of steps) {
          step(x)
          await pause()
        }
        expect(shows(x)).toEqual(done)
        await same(x)
        for (const _ of steps) {
          x.ed.undo()
          await pause()
        }
        expect(shows(x)).toEqual(was)
        expect(await same(x)).toBe(await body(file))
        for (const _ of steps) {
          x.ed.redo()
          await pause()
        }
        expect(shows(x)).toEqual(done)
        await same(x)
        for (const _ of steps) x.ed.undo()
        await same(x)
        x.client.destroy()
      })

  test('undone, the file is the one opened', async () => {
    const src = await doc()
    const x = await load(src)
    opDelete(x.ed, at(0, 1, 6, 1))
    await settle(x)
    x.ed.undo()
    await settle(x)
    expect(await body(await x.client.call('save'))).toBe(await body(src))
    x.client.destroy()
  })

  test('the section properties are written as the file has them', async () => {
    const x = await load(await doc())
    opBackspace(x.ed, at(1, 0))
    await settle(x)
    expect(sects(await same(x)).slice(0, 2)).toEqual([A, B])
    x.client.destroy()
  })

  test('a break is written with the namespaces declared on what it leaves', async () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    // the prefixes as the file has them, the relationships' declared on the paragraph properties, the paragraph, or what it is in
    const two = para('Two', A)
    const other = `<x:p xmlns:x="${W}" xmlns:q="${REL}">${two.slice(5, -6).replace(/<(\/?)w:/g, '<$1x:').replace(/ w:/g, ' x:').replace('r:id', 'q:id')}</x:p>`
    const plain = `<p xmlns="${W}" xmlns:r='${REL}'>${two.slice(5, -6).replace(/<(\/?)w:/g, '<$1')}</p>`
    const sources = [
      two.replace('<w:pPr>', `<w:pPr xmlns:r="${REL}">`),
      `<w:sdt xmlns:r="${REL}"><w:sdtContent>${two}</w:sdtContent></w:sdt>`,
      other,
      plain,
    ]
    for (const src of sources) {
      const xml = wordPart('document', `<w:body>${para('One') + src + para('Three')}<w:sectPr/></w:body>`).replace(` xmlns:r="${REL}"`, '')
      const x = await load(await bareDocx('', { ...HEADERS, files: { ...HEADERS.files, 'word/document.xml': xml } }))
      expect(shows(x)).toEqual(['One', 'Two', '§10000', 'Three'])
      opBackspace(x.ed, at(1, 0))
      expect(shows(x)).toEqual(['OneTwo', '§10000', 'Three'])
      const saved = await same(x)
      const [, joined] = /<w:p>(<w:pPr>.*?<\/w:pPr>)/.exec(saved)!
      const [, prefix] = /<(?:\w+:)?headerReference [^>]*?(\w+):id="rH1"/.exec(joined)!
      expect(joined).toContain(`xmlns:${prefix}=${src === plain ? `'${REL}'` : `"${REL}"`}`)
      if (src === other) expect(joined).toContain(`<x:sectPr xmlns:x="${W}"`)
      if (src === plain) expect(joined).toContain(`<sectPr xmlns="${W}"`)
      x.client.destroy()
    }
  })

  test('a paragraph left for a break stays in its content control, or out of the one before', async () => {
    const inside = (xml: string) => sects(/<w:sdtContent>([\s\S]*)<\/w:sdtContent>/.exec(xml)![1])
    for (const [src, held] of [
      [control(para('In') + para('One')) + para('Two', A) + para('Three') + para('Four', B) + para('Five'), [A]],
      [para('In') + para('One') + para('Two', A) + control(para('Three') + para('Four', B)) + para('Five'), [B]],
    ] as const) {
      const x = await load(await bareDocx(src, HEADERS))
      opDelete(x.ed, at(1, 1, 5, 1))
      expect(shows(x)).toEqual(['In', 'Oour', '§10000', '', '§11000', 'Five'])
      expect(inside(await same(x))).toEqual([...held])
      x.client.destroy()
    }
  })

  for (const [name, inner] of KEPT)
    test(`a paragraph nobody edited is written as the file has it but for its section break: ${name}`, async () => {
      const src = await bareDocx(para('One') + rich(inner, A) + para('Three', B) + para('Four'), COMMENT)
      const x = await load(src)
      const was = await body(src)
      const saved = async () => (await settle(x), body(await x.client.call('save')))
      putTable(x, 1)
      const without = await saved()
      expect(without).toContain(para('One') + rich(inner) + '<w:tbl>')
      expect(sects(without).slice(0, 2)).toEqual([A, B])
      x.ed.undo()
      expect(await saved()).toBe(was)
      x.ed.redo()
      expect(await saved()).toBe(without)
      // edited since, and the edit taken back
      opInsert(x.ed, at(1, 0), 'x')
      const edited = await saved()
      expect(edited).toMatch(/<w:t[^>]*>xTwo/)
      expect(sects(edited).slice(0, 2)).toEqual([A, B])
      expect(edited.indexOf(A)).toBeGreaterThan(edited.indexOf('</w:tbl>'))
      x.ed.undo()
      expect(await saved()).toBe(without)
      // the same text deleted by hand: the content is the file's again
      opInsert(x.ed, at(1, 0), 'x')
      opDelete(x.ed, at(1, 0, 1, 1))
      expect(await saved()).toBe(without)
      for (let i = 0; i < 2; i++) x.ed.undo()
      expect(await saved()).toBe(without)
      x.ed.undo()
      expect(await saved()).toBe(was)
      // another break in place of its own
      const [two, three] = x.st.blocks.filter((b): b is Paragraph => b.t === 'p').slice(1)
      await x.client.call('docx.edit', { anchor: two.pid!, list: [{ ...paraSpec([two]), keepSect: three.pid }] })
      expect(await saved()).toBe(was.replace(A, B))
      x.client.destroy()
    })

  test('a break in an mc:AlternateContent is the one shown, wherever it goes', async () => {
    const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
    const alt = `<mc:AlternateContent xmlns:mc="${MC}" xmlns:w14="urn:w14"><mc:Choice Requires="w14">${A}</mc:Choice><mc:Fallback>${B}</mc:Fallback></mc:AlternateContent>`
    const src = await bareDocx(para('One') + para('Two', alt) + para('Three'), HEADERS)
    for (const [edit, want] of [
      [(x: E) => opBackspace(x.ed, at(1, 0)), ['OneTwo', '§10000', 'Three']],
      [(x: E) => opEnter(x.ed, at(1, 1)), ['One', 'T', 'wo', '§10000', 'Three']],
      [(x: E) => putTable(x, 1), ['One', 'Two', '[]', '', '§10000', 'Three']],
    ] as const) {
      const x = await load(src)
      edit(x)
      expect(shows(x)).toEqual([...want])
      await same(x)
      x.ed.undo()
      expect(await same(x)).toBe(await body(src))
      x.client.destroy()
    }
  })

  test('page setup, header and first page changed after the join reach the section', async () => {
    const x = await load(await doc())
    opDelete(x.ed, at(0, 1, 1, 1))
    await x.ed.setPage({ ml: 100 })
    await x.ed.setHeaderFooter({ parts: { footer: [{ text: 'New footer' }] }, titlePg: true })
    await settle(x)
    const all = sects(await body(await x.client.call('save')))
    expect(all.length).toBe(3)
    for (const s of all) {
      expect(s).toContain('w:left="2000"')
      expect(s).toContain('<w:footerReference')
      expect(s).toContain('<w:titlePg/>')
    }
    expect(all[0]).toContain('w:w="10000"')
    expect(all[0]).toContain(header(1))
    for (let i = 0; i < 2; i++) x.ed.undo()
    await Bun.sleep(5)
    await settle(x)
    const back = sects(await body(await x.client.call('save')))
    expect(back.length).toBe(3)
    for (const s of back) {
      expect(s).toContain('w:left="1440"')
      expect(s).not.toContain('<w:titlePg/>')
    }
    expect(back[0]).toContain(header(1))
    x.client.destroy()
  })

  test('an edit of a paragraph looks at what is next to it, not at the whole document', async () => {
    const x = await load(await bareDocx(para('abcd').repeat(2000) + para('Two', A) + para('Three')))
    let reads = 0
    x.st.blocks = new Proxy(x.st.blocks, { get: (t, k, self) => (typeof k === 'string' && /^\d/.test(k) && reads++, Reflect.get(t, k, self)) })
    opInsert(x.ed, at(1000, 1), 'X')
    opInsert(x.ed, at(1000, 0, 1000, 1), 'Y')
    expect(reads).toBeLessThan(200)
    x.client.destroy()
  })

  test('a paragraph pasted at the end of one that ends a section ends it now', async () => {
    const x = await load(await doc())
    paste(x, at(1, 3), '<p>p</p><p>q</p>')
    await Bun.sleep(5)
    expect(shows(x)).toEqual(['One', 'Twop', 'q', '§10000', ...TAIL])
    await same(x)
    paste(x, at(1, 4), '<table><tr><td>t</td></tr></table>')
    await Bun.sleep(5)
    expect(shows(x)).toEqual(['One', 'Twop', '[t]', '', 'q', '§10000', ...TAIL])
    await same(x)
    x.client.destroy()
  })

  test('a deletion from a paragraph a page break cuts over a table: taken back, made again and taken back, wherever it starts and ends', async () => {
    const src = await bareDocx(cut('One', 'Oo') + table([['t']]) + para('Two') + para('End'))
    for (const [i, len] of [[0, 3], [1, 2]] as const)
      for (let from = 0; from <= len; from++)
        for (let to = 0; to <= 3; to++) {
          const x = await load(src)
          const state = async () => [shows(x), await same(x)]
          const start = await state()
          opDelete(x.ed, at(i, from, 3, to))
          const gone = await state()
          for (const [k, want] of [['undo', start], ['redo', gone], ['undo', start]] as const) {
            x.ed[k]()
            expect([i, from, to, k, ...(await state())]).toEqual([i, from, to, k, ...want])
          }
          x.client.destroy()
        }
  })
})

describe('section breaks of joined paragraphs, several editors', () => {
  async function room(src: Blob, n = 2) {
    const hub = new CollabHub()
    const open = async (name: string) => {
      const x = await load(src)
      registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
      return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name } }) }
    }
    const all: Awaited<ReturnType<typeof open>>[] = []
    for (let i = 0; i < n; i++) all.push(await open('u' + i))
    const quiet = async () => {
      for (let i = 0; i < 500; i++) {
        await Bun.sleep(3)
        await Promise.all(all.map((x) => x.collab.session.idle()))
        if (all.every((x) => !x.ed.busy && x.collab.pending === 0 && x.collab.status === 'live') && new Set(all.map((x) => x.collab.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    /** every copy, and one made from the room's history, holds and saves the same document: what it shows */
    const agree = async () => {
      await quiet()
      const xml = await same(all[0])
      const digest = await all[0].client.direct('collab.digest')
      for (const x of all.slice(1)) {
        expect(shows(x)).toEqual(shows(all[0]))
        expect(await same(x)).toBe(xml)
        expect(await x.client.direct('collab.digest')).toBe(digest)
      }
      const late = await load(src)
      registerHost(late.client, 'docx', { editor: late.ed, st: late.st })
      const snap = await compact(late.client, { batches: hub.rooms.get('d')!.log })
      expect(shows(late)).toEqual(shows(all[0]))
      expect(await late.client.direct('collab.digest')).toBe(digest)
      const joined = await load(src)
      registerHost(joined.client, 'docx', { editor: joined.ed, st: joined.st })
      await compact(joined.client, { from: structuredClone(snap), batches: [] })
      expect(shows(joined)).toEqual(shows(all[0]))
      expect(await joined.client.direct('collab.digest')).toBe(digest)
      late.client.destroy()
      joined.client.destroy()
    }
    const close = () => all.forEach((x) => (x.collab.close(), x.client.destroy()))
    await quiet()
    return { all, quiet, agree, close }
  }

  for (const { name, src = doc, steps, done } of CASES)
    test(`${name}: every copy has it`, async () => {
      const r = await room(await src())
      const [a] = r.all
      for (const step of steps) step(a)
      await r.agree()
      expect(shows(a)).toEqual(done)
      for (const _ of steps) a.ed.undo()
      await r.agree()
      for (const _ of steps) a.ed.redo()
      await r.agree()
      r.close()
    })

  test('a paragraph nobody edited, its section break moved to another: every copy saves it as the file has it', async () => {
    for (const [, inner] of KEPT) {
      const src = await bareDocx(para('One') + rich(inner, A) + para('Three', B) + para('Four'), COMMENT)
      const r = await room(src)
      const [a, b] = r.all
      putTable(a, 1)
      await r.agree()
      expect(await body(await b.client.call('save'))).toContain(rich(inner))
      // (edited by the other one, and the edit taken back)
      opInsert(b.ed, at(1, 0), 'x')
      await r.agree()
      b.ed.undo()
      await r.agree()
      expect(await body(await a.client.call('save'))).toContain(rich(inner))
      a.ed.undo()
      await r.agree()
      expect(await body(await b.client.call('save'))).toBe(await body(src))
      r.close()
    }
  })

  test('one joins the paragraph that ends a section while the other splits it', async () => {
    for (const first of [0, 1]) {
      const r = await room(await doc())
      const both = [() => opBackspace(r.all[0].ed, at(1, 0)), () => opEnter(r.all[1].ed, at(1, 1))]
      both[first]()
      both[1 - first]()
      await r.agree()
      expect(shows(r.all[0]).filter((s) => s.startsWith('§'))).toEqual(['§10000', '§11000'])
      r.close()
    }
  })

  // (the paragraphs of `doc`: One, Two and a break, Three, Four and a break, Five)
  const back = (p: number) => (x: E) => opBackspace(x.ed, at(p, 0))
  const enter = (p: number, o: number) => (x: E) => opEnter(x.ed, at(p, o))
  const REST = ['§10000', ...TAIL]
  const PAIRS: [name: string, a: (x: E) => void, b: (x: E) => void, want: string[]][] = [
    ['both join the paragraph that ends a section', back(1), (x) => opDeleteForward(x.ed, at(0, 3)), ['OneTwo', ...REST]],
    ['a join, and Enter at its end', back(1), enter(1, 3), ['OneTwo', '', ...REST]],
    ['both split it', enter(1, 1), enter(1, 2), ['One', 'T', 'w', 'o', ...REST]],
    ['a deletion up to it, and Enter in what is left', (x) => opDelete(x.ed, at(0, 1, 1, 1)), enter(1, 2), ['Ow', 'o', ...REST]],
    ['a join, and lines pasted at its end', back(1), (x) => opInsert(x.ed, at(1, 3), 'x\ny'), ['OneTwox', 'y', ...REST]],
    ['a join before the break, and one after it', back(1), back(4), ['OneTwo', '§10000', 'ThreeFour', '§11000', 'Five']],
    ['Enter before the break, and one after it', enter(1, 2), enter(3, 0), ['One', 'Tw', 'o', '§10000', '', ...TAIL]],
  ]
  for (const [name, a, b, want] of PAIRS)
    test(`two at the same moment beside a break, ${name}: each break is there once`, async () => {
      for (const first of [0, 1]) {
        const r = await room(await doc())
        const check = async () => {
          await r.agree()
          expect(shows(r.all[0]).filter((s) => s.startsWith('§'))).toEqual(['§10000', '§11000'])
        }
        for (const who of [first, 1 - first]) [a, b][who](r.all[who])
        await check()
        expect(shows(r.all[0])).toEqual(want)
        for (const k of ['undo', 'redo'] as const)
          for (const x of r.all) {
            x.ed[k]()
            await check()
          }
        r.close()
      }
    })

  test('a deletion over a break leaves the same breaks at every copy, taken back and made again too', async () => {
    const r = await room(await bareDocx(para('ab', A) + para('cd') + para('ef'), HEADERS))
    const [a] = r.all
    opDelete(a.ed, at(0, 1, 2, 1))
    for (const [k, want] of [['undo', ['ad', '§10000', 'ef']], ['redo', ['ab', '§10000', 'cd', 'ef']], ['undo', ['ad', '§10000', 'ef']]] as const) {
      await r.agree()
      for (const x of r.all) expect(shows(x)).toEqual([...want])
      a.ed[k]()
    }
    await r.agree()
    r.close()
  })

  test('a table pasted at the start of what follows a page break: the page break stays before it, the section break after it', async () => {
    const r = await room(await bareDocx(para('Start') + cut('One', 'Oo', A) + para('Two'), HEADERS))
    const [a] = r.all
    paste(a, at(2, 0), '<table><tr><td>T</td></tr></table>')
    await Bun.sleep(5)
    await r.agree()
    expect(shows(a)).toEqual(['Start', 'One', '^', '[T]', 'Oo', '§10000', 'Two'])
    opInsert(a.ed, at(1, 0), 'x')
    await r.agree()
    a.ed.undo()
    a.ed.undo()
    await r.agree()
    expect(shows(a)).toEqual(['Start', 'One', '^Oo', '§10000', 'Two'])
    r.close()
  })

  test('one puts a table after the paragraph that ends a section while the other splits it', async () => {
    for (const first of [0, 1]) {
      const r = await room(await doc())
      ;(r.all[0].ed.input as { sel: () => Sel | null }).sel = () => at(1, 3)
      const both = [() => r.all[0].ed.insertTable(1, 1), () => opEnter(r.all[1].ed, at(1, 1))]
      both[first]()
      both[1 - first]()
      await r.agree()
      r.close()
    }
  })

  // A known limit: the editors show the table before the break. In the file only a paragraph can hold a break, and none
  // is left after the table, so it is written with the one before the table: opened again, the table is after the break.
  test('one joins two paragraphs while the other puts a table between them: the file has the break, but before the table', async () => {
    for (const first of [0, 1]) {
      const r = await room(await doc())
      ;(r.all[1].ed.input as { sel: () => Sel | null }).sel = () => at(0, 3)
      const both = [() => opBackspace(r.all[0].ed, at(1, 0)), () => r.all[1].ed.insertTable(1, 1)]
      both[first]()
      both[1 - first]()
      await r.quiet()
      expect(shows(r.all[1])).toEqual(shows(r.all[0]))
      const files = await Promise.all(r.all.map(async (x) => body(await x.client.call('save'))))
      expect(files[1]).toBe(files[0])
      expect(sects(files[0]).slice(0, 2)).toEqual([A, B])
      expect(shows(r.all[0])).toEqual(['OneTwo', '[]', '§10000', ...TAIL])
      const again = await load(await r.all[0].client.call('save'))
      expect(shows(again)).toEqual(['OneTwo', '§10000', '[]', ...TAIL])
      again.client.destroy()
      // (a join undone, or one more paragraph: the break is where it is shown again)
      r.all[0].ed.undo()
      await r.quiet()
      const xml = await body(await r.all[0].client.call('save'))
      expect(sects(xml).slice(0, 2)).toEqual([A, B])
      expect(sects(xml).length).toBe(3)
      r.close()
    }
  })

  test('a table right after a break, deleted and brought back, stands where it stood for the other', async () => {
    const r = await room(await bareDocx(para('One', A) + table([['a']]) + para('Two')))
    const [a] = r.all
    ;(a.ed.input as { sel: () => Sel | null }).sel = () => at('2.0.0.0', 0)
    a.ed.tableOp('delTable')
    await r.quiet()
    a.ed.undo()
    await r.agree()
    expect(shows(a)).toEqual(['One', '§10000', '[a]', 'Two'])
    r.close()
  })
})

describe('a section break from a peer', () => {
  test('one that names no section of the file is not written, and nothing else is', async () => {
    for (const from of [1, 999, -1, 1.5, NaN, '2', {}, [2], '__proto__']) {
      const x = await load(await doc())
      const i = x.st.blocks.findIndex((b) => b.t === 'sect')
      x.st.blocks[i] = { ...x.st.blocks[i], from } as unknown as Block
      opInsert(x.ed, at(1, 3), '!')
      await settle(x)
      const xml = await body(await x.client.call('save'))
      expect(xml).toContain('Two')
      expect(sects(xml).length).toBe(2)
      x.client.destroy()
    }
  })

  test('one of an older client, which says no section, is that of the paragraph before it', async () => {
    const x = await load(await doc())
    const i = x.st.blocks.findIndex((b) => b.t === 'sect')
    x.st.blocks[i] = { ...x.st.blocks[i], from: undefined } as unknown as Block
    opInsert(x.ed, at(1, 3), '!')
    await same(x)
    x.client.destroy()
  })
})

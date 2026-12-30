import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { paraSpec } from '../src/core/docx/spec'
import { numberControls } from '../src/core/docx/writer'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { plen, type RRun, type Sel } from '../src/react/edit/rich'
import { registerHost } from '../src/collab/hosts'
import { problems } from './docx-valid'
import type { Block, EditResult, Inline, Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from './docx-builder'

/**
 * An edited paragraph is written again from the model: what the model does not hold of the paragraph is lost. These are
 * the paragraphs one edit (a "!" after the first text, or what `edit` does to the runs) must leave as they were.
 */
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const LINK = `<Relationship Id="rId50" Type="${R}/hyperlink" Target="https://example.com/" TargetMode="External"/>`

async function editSave(body: string, edit?: (runs: Inline[]) => Inline[], parts: { rels?: string } = { rels: LINK }) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(await bareDocx(body, parts), {})
  await engine.call('docx.start', [])
  const ps = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
  // (the parts a page break splits a paragraph into are written together)
  for (const pid of new Set(ps.map((p) => p.pid!))) {
    const next = ps
      .filter((p) => p.pid === pid)
      .map((p, part) => ({ ...p, edited: true, runs: edit ? edit(p.runs) : p.runs.map((r, i) => (!part && i === 0 && r.t === 'text' ? { ...r, text: r.text + '!' } : r)) }))
    await engine.call('docx.edit', [{ anchor: pid, list: [paraSpec(next)] }])
  }
  const saved = (await engine.call('save', [])) as Blob
  const xml = await (await ZipArchive.open(new BlobSource(saved))).text('word/document.xml')
  const out = xml.slice(xml.indexOf('<w:body>'), xml.indexOf('<w:sectPr'))
  return { ps, xml: out, paras: out.split('</w:p>').filter((x) => x.includes('<w:p')).map((x) => x + '</w:p>') }
}

describe('an edited paragraph keeps what the model does not edit', () => {
  test('w:sym stays a symbol of its font, one character in the model', async () => {
    const body = '<w:p><w:r><w:t>A</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:sym w:font="Wingdings" w:char="F0E0"/></w:r><w:r><w:t>B</w:t></w:r></w:p>'
    const { ps, xml } = await editSave(body)
    expect(ps[0].runs.map((r) => r.t)).toEqual(['text', 'ref', 'text'])
    const sym = ps[0].runs[1]
    expect(sym.t === 'ref' && sym.sym).toEqual({ font: 'Wingdings', char: 'F0E0' })
    // the view shows the character it is
    expect(sym.t === 'ref' && sym.text).toBe('➔')
    expect(xml).toContain('<w:r><w:rPr><w:b/></w:rPr><w:sym w:font="Wingdings" w:char="F0E0"/></w:r>')
    expect(xml).not.toMatch(/[à➔]/)
  })

  test('a symbol sharing a run with text is written back alone, once', async () => {
    const body = '<w:p><w:r><w:t>x</w:t><w:sym w:font="Symbol" w:char="F061"/><w:t>y</w:t></w:r></w:p>'
    const { xml } = await editSave(body)
    expect(xml.match(/<w:sym /g)?.length).toBe(1)
    expect(xml).toContain('<w:sym w:font="Symbol" w:char="F061"/>')
  })

  test('the paragraph mark\'s run properties are not given to the runs of the paragraph', async () => {
    const body = '<w:p><w:pPr><w:rPr><w:b/><w:sz w:val="40"/></w:rPr></w:pPr><w:r><w:t>Plain</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>own</w:t></w:r></w:p>'
    const { xml } = await editSave(body)
    expect(xml).toContain('<w:r><w:t xml:space="preserve">Plain!</w:t></w:r>')
    expect(xml).toContain('<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">own</w:t></w:r>')
    expect(xml).toContain('<w:pPr><w:rPr><w:b/><w:sz w:val="40"/></w:rPr></w:pPr>')
  })

  test('text typed in (no source run) starts from the paragraph mark\'s properties', async () => {
    const body = '<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t>old</w:t></w:r></w:p>'
    const { xml } = await editSave(body, (runs) => runs.map((r) => (r.t === 'text' ? { ...r, text: 'new', src: undefined } : r)))
    expect(xml).toContain('<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">new</w:t></w:r>')
  })

  test('a bookmark stays between the runs it stood between', async () => {
    const body =
      '<w:p><w:r><w:t xml:space="preserve">Pre </w:t></w:r><w:bookmarkStart w:id="7" w:name="bm1"/><w:r><w:t>marked</w:t></w:r><w:bookmarkEnd w:id="7"/><w:r><w:t xml:space="preserve"> post</w:t></w:r></w:p>'
    const { xml } = await editSave(body)
    expect(xml).toContain(
      '<w:r><w:t xml:space="preserve">Pre !</w:t></w:r><w:bookmarkStart w:id="7" w:name="bm1"/><w:r><w:t xml:space="preserve">marked</w:t></w:r><w:bookmarkEnd w:id="7"/><w:r><w:t xml:space="preserve"> post</w:t></w:r>',
    )
  })

  test('a bookmark goes on around its text when the text before it changes length, and when its own text is edited', async () => {
    const body =
      '<w:p><w:r><w:t xml:space="preserve">Pre </w:t></w:r><w:bookmarkStart w:id="7" w:name="bm1"/><w:r><w:t>marked</w:t></w:r><w:bookmarkEnd w:id="7"/><w:r><w:t xml:space="preserve"> post</w:t></w:r></w:p>'
    const { xml } = await editSave(body, (runs) => runs.map((r) => (r.t === 'text' && r.text === 'marked' ? { ...r, text: 'MARKED' } : r)))
    expect(xml).toContain('<w:bookmarkStart w:id="7" w:name="bm1"/><w:r><w:t xml:space="preserve">MARKED</w:t></w:r><w:bookmarkEnd w:id="7"/>')
    expect(xml.indexOf('Pre ')).toBeLessThan(xml.indexOf('bookmarkStart'))
  })

  test('a bookmark whose runs are all gone goes to the paragraph\'s ends, as before; one after the last run stays last', async () => {
    const body =
      '<w:p><w:r><w:t>a</w:t></w:r><w:bookmarkStart w:id="1" w:name="gone"/><w:r><w:t>b</w:t></w:r><w:bookmarkEnd w:id="1"/><w:r><w:t>c</w:t></w:r><w:bookmarkStart w:id="2" w:name="tail"/></w:p>'
    const { xml } = await editSave(body, (runs) => [{ t: 'text', text: 'retyped', s: {} }, ...runs.slice(0, 0)])
    expect(xml).toMatch(/<w:p><w:bookmarkStart w:id="1" w:name="gone"\/><w:r>.*retyped.*<\/w:r><w:bookmarkEnd w:id="1"\/><w:bookmarkStart w:id="2" w:name="tail"\/><\/w:p>/)
  })

  test('permission ranges and move ranges are points too', async () => {
    const body =
      '<w:p><w:r><w:t xml:space="preserve">a </w:t></w:r><w:permStart w:id="5" w:edGrp="everyone"/><w:r><w:t>b</w:t></w:r><w:permEnd w:id="5"/><w:r><w:t xml:space="preserve"> c</w:t></w:r></w:p>'
    const { xml } = await editSave(body)
    expect(xml).toContain('<w:permStart w:id="5" w:edGrp="everyone"/><w:r><w:t xml:space="preserve">b</w:t></w:r><w:permEnd w:id="5"/>')
  })

  test('a hyperlink keeps its tooltip, history, frame and document location', async () => {
    const body =
      '<w:p><w:r><w:t xml:space="preserve">Link: </w:t></w:r><w:hyperlink r:id="rId50" w:tooltip="Hover me" w:history="1" w:tgtFrame="_blank" w:docLocation="sec2"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>site</w:t></w:r></w:hyperlink></w:p>'
    const { xml } = await editSave(body)
    expect(xml).toContain('<w:hyperlink r:id="rId50" w:tooltip="Hover me" w:history="1" w:tgtFrame="_blank" w:docLocation="sec2"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t xml:space="preserve">site</w:t></w:r></w:hyperlink>')
  })

  test('two hyperlinks of one target stay two; an internal link keeps its anchor and attributes', async () => {
    const body =
      '<w:p><w:r><w:t>x</w:t></w:r><w:hyperlink w:anchor="top" w:tooltip="t1"><w:r><w:t>a</w:t></w:r></w:hyperlink><w:hyperlink w:anchor="top" w:tooltip="t2"><w:r><w:t>b</w:t></w:r></w:hyperlink></w:p>'
    const { xml } = await editSave(body)
    expect(xml).toContain('<w:hyperlink w:anchor="top" w:tooltip="t1"><w:r><w:t xml:space="preserve">a</w:t></w:r></w:hyperlink><w:hyperlink w:anchor="top" w:tooltip="t2"><w:r><w:t xml:space="preserve">b</w:t></w:r></w:hyperlink>')
  })

  test('text typed at the end of a link goes on in that link', async () => {
    const body = '<w:p><w:hyperlink r:id="rId50" w:tooltip="Hover me"><w:r><w:t>site</w:t></w:r></w:hyperlink></w:p>'
    const { xml } = await editSave(body, (runs) => [...runs, { ...(runs[0] as Extract<Inline, { t: 'text' }>), text: '!', src: undefined }])
    expect(xml.match(/<w:hyperlink /g)?.length).toBe(1)
    expect(xml).toContain('w:tooltip="Hover me"')
  })

  test('tracked changes keep their ids; a change split by editing, and a copy, get fresh ones', async () => {
    const body =
      '<w:p><w:ins w:id="3" w:author="Bob" w:date="2024-01-01T00:00:00Z"><w:r><w:t>inserted</w:t></w:r></w:ins><w:del w:id="4" w:author="Bob" w:date="2024-01-01T00:00:00Z"><w:r><w:delText>deleted</w:delText></w:r></w:del></w:p>'
    const kept = await editSave(body)
    expect(kept.xml).toContain('<w:ins w:id="3" w:author="Bob"')
    expect(kept.xml).toContain('<w:del w:id="4" w:author="Bob"')
    // (text typed into it, not tracked: two pieces of the change; two pieces side by side are one change again)
    const split = await editSave(body, (runs) =>
      runs.flatMap((r): Inline[] => (r.t === 'text' && r.tc?.k === 'ins' ? [{ ...r, text: 'ins' }, { t: 'text', text: ' typed ', s: r.s }, { ...r, text: 'erted' }] : [r])),
    )
    const ids = [...split.xml.matchAll(/<w:ins w:id="(\d+)"/g)].map((m) => m[1])
    expect(ids.length).toBe(2)
    expect(ids[0]).toBe('3')
    expect(new Set([...ids, '4']).size).toBe(3)
  })

  test('a non-breaking and an optional hyphen are written as the elements they were read from', async () => {
    const body = '<w:p><w:r><w:t>a</w:t><w:noBreakHyphen/><w:t>b</w:t><w:softHyphen/><w:t>c</w:t></w:r></w:p>'
    const { xml } = await editSave(body)
    expect(xml).toContain('<w:noBreakHyphen/>')
    expect(xml).toContain('<w:softHyphen/>')
    expect(xml).not.toContain('‑')
    expect(xml).not.toContain('­')
  })

  test('runs the model reads no text from stay: current page number and date elements, ruby, simple fields, smart tags, moves', async () => {
    const body =
      '<w:p><w:r><w:t>X</w:t></w:r><w:r><w:pgNum/></w:r><w:r><w:dayShort/></w:r>' +
      '<w:r><w:ruby><w:rt><w:r><w:t>rt</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>base</w:t></w:r></w:rubyBase></w:ruby></w:r>' +
      '<w:fldSimple w:instr=" MERGEFIELD x "><w:r><w:rPr><w:b/></w:rPr><w:t>val</w:t></w:r></w:fldSimple>' +
      '<w:smartTag w:uri="u" w:element="place"><w:r><w:t>Paris</w:t></w:r></w:smartTag>' +
      '<w:moveFrom w:id="2" w:author="A" w:date="2024-01-01T00:00:00Z"><w:r><w:delText>mv</w:delText></w:r></w:moveFrom>' +
      '<w:r><w:rPr><w:b/><w:rPrChange w:id="9" w:author="A" w:date="2024-01-01T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>fmt</w:t></w:r></w:p>'
    const { xml } = await editSave(body)
    for (const part of ['<w:pgNum/>', '<w:dayShort/>', '<w:rubyBase>', '<w:fldSimple w:instr=" MERGEFIELD x ">', '<w:smartTag w:uri="u" w:element="place">', '<w:moveFrom w:id="2"', '<w:rPrChange w:id="9"'])
      expect(xml).toContain(part)
  })
})

describe('an edited paragraph is written from what it holds, not from how the model cuts it', () => {
  test('text runs written alike, one after the other, are one run: whatever look the model shows them with', async () => {
    const body = '<w:p><w:r><w:t>One two</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> bold</w:t></w:r></w:p>'
    // the model cuts the first run in two, with a look shown differently (as one copy can, before the styles are
    // applied again): nothing of it is written. The bold text is edited: the paragraph is written from the model.
    const { xml } = await editSave(body, (runs) =>
      runs.flatMap((r, i): Inline[] => (r.t !== 'text' ? [r] : i === 0 ? [{ ...r, text: 'One ' }, { ...r, text: 'two', s: { ...r.s, sz: 26 } }] : [{ ...r, text: r.text + '!' }])),
    )
    expect(xml).toContain('<w:r><w:t xml:space="preserve">One two</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> bold!</w:t></w:r>')
  })
})

describe('tracked changes are written by what the document holds, not by how often it was written', () => {
  const body = '<w:p><w:r><w:t xml:space="preserve">Plain text</w:t></w:r></w:p><w:p><w:r><w:t>Other</w:t></w:r></w:p>'
  const mark = { k: 'ins' as const, author: 'Ann', date: '2026-12-01T10:00:00Z' }
  /** the document.xml saved after the first paragraph got a suggestion, written `times` times */
  async function suggested(times: number, cut = false) {
    const events: { event: string; data: any }[] = []
    const engine = new Engine((event, data) => events.push({ event, data }))
    await engine.open(await bareDocx(body), {})
    await engine.call('docx.start', [])
    const [p] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
    const plain = p.runs[0] as Extract<Inline, { t: 'text' }>
    // (`cut`: the model holds the suggestion as two runs, a look shown differently on one: not written)
    const added: Inline[] = cut
      ? [{ t: 'text', text: ' ad', s: plain.s, tc: mark }, { t: 'text', text: 'ded', s: { ...plain.s, sz: 26 }, tc: mark }]
      : [{ t: 'text', text: ' added', s: plain.s, tc: mark }]
    for (let i = 0; i < times; i++) await engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([{ ...p, runs: [plain, ...added], edited: true }])] }])
    const saved = (await engine.call('save', [])) as Blob
    return (await ZipArchive.open(new BlobSource(saved))).text('word/document.xml')
  }

  test('a suggestion written once or three times is saved the same, numbered after the file’s own', async () => {
    const [once, thrice] = await Promise.all([suggested(1), suggested(3)])
    expect(thrice).toBe(once)
    expect(once).toMatch(/<w:ins w:id="\d+" w:author="Ann" w:date="2026-12-01T10:00:00Z"><w:r><w:t xml:space="preserve"> added<\/w:t><\/w:r><\/w:ins>/)
  })

  test('a suggestion converted again is still one made since the document was opened (no id of the file): typing next to it goes on with it', async () => {
    const events: { event: string; data: any }[] = []
    const engine = new Engine((event, data) => events.push({ event, data }))
    await engine.open(await bareDocx(body), {})
    await engine.call('docx.start', [])
    const [p] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
    const runs: Inline[] = [p.runs[0], { t: 'text', text: ' added', s: (p.runs[0] as { s: object }).s, tc: mark }]
    const res = (await engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([{ ...p, runs, edited: true }])], want: true }])) as EditResult
    const back = (res.blocks[p.pid!] as Paragraph[])[0].runs.find((r) => r.t === 'text' && r.tc)
    expect(back && back.t === 'text' && back.tc).toEqual({ ...mark, id: undefined })
  })

  test('a suggestion the model holds in two runs written alike is one change', async () => {
    expect(await suggested(1, true)).toBe(await suggested(1))
  })
})

describe('lists the editor makes are numbered by their kind, not by the order they were made in', () => {
  test('a bulleted and a numbered list made in either order: the same numbering, the same paragraphs', async () => {
    const body = '<w:p><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r></w:p>'
    const save = async (order: ('bullet' | 'number')[]) => {
      const events: { event: string; data: any }[] = []
      const engine = new Engine((event, data) => events.push({ event, data }))
      await engine.open(await bareDocx(body), {})
      await engine.call('docx.start', [])
      const ps = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
      for (const list of order) {
        const p = ps[list === 'bullet' ? 0 : 1]
        await engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([{ ...p, pd: { list }, edited: true }])] }])
      }
      const zip = await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))
      return [await zip.text('word/document.xml'), await zip.text('word/numbering.xml')]
    }
    const [one, other] = await Promise.all([save(['bullet', 'number']), save(['number', 'bullet'])])
    expect(other).toEqual(one)
    expect(one[1]).toContain('w:numFmt w:val="bullet"')
  })
})

describe('pictures the editor puts in are numbered by where they stand, not by how often they were written', () => {
  const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
  const body = '<w:p><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:drawing><wp:inline><wp:docPr id="9000" name="Picture 9000"/></wp:inline></w:drawing></w:r></w:p>'

  test('a picture written once or three times is saved the same, after the ids of the file’s own drawings', async () => {
    const save = async (times: number) => {
      const events: { event: string; data: any }[] = []
      const engine = new Engine((event, data) => events.push({ event, data }))
      await engine.open(await bareDocx(body), {})
      await engine.call('docx.start', [])
      const [p] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
      const { rid, path } = (await engine.call('docx.image', [PNG.slice().buffer, 'png'])) as { rid: string; path: string }
      const runs: Inline[] = [...p.runs, { t: 'img', rid, target: path, w: 10, h: 10 }]
      for (let i = 0; i < times; i++) await engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([{ ...p, runs, edited: true }])] }])
      const zip = await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))
      return zip.text('word/document.xml')
    }
    const [once, thrice] = await Promise.all([save(1), save(3)])
    expect(thrice).toBe(once)
    expect(once).toContain('<wp:docPr id="9001" name="Picture 9001"/>')
    expect(once).toContain('<pic:cNvPr id="9001" name="Picture"/>')
  })
})

describe('runs that look alike under their style keep what is their own', () => {
  test('bold of a run of its own, in a paragraph whose style is bold, stays the run’s when the paragraph is edited', async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>'
    const body = '<w:p><w:pPr><w:pStyle w:val="Strong"/></w:pPr><w:r><w:t xml:space="preserve">Plain </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r><w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>'
    const events: { event: string; data: any }[] = []
    const engine = new Engine((event, data) => events.push({ event, data }))
    await engine.open(await bareDocx(body, { styles }), {})
    await engine.call('docx.start', [])
    const [p] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
    // all three look bold (the style's, the run's own): the model keeps them apart all the same
    expect(p.runs.map((r) => (r.t === 'text' ? r.text : r.t))).toEqual(['Plain ', 'bold', ' tail'])
    const runs = p.runs.map((r, i) => (i === 2 && r.t === 'text' ? { ...r, text: r.text + '!' } : r))
    await engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([{ ...p, runs, edited: true }])] }])
    const xml = await (await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))).text('word/document.xml')
    // (with another style, or none, "bold" is still bold)
    expect(xml).toContain('<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">bold</w:t></w:r>')
  })
})

describe('a list marker looks as its paragraph mark does, however it came to be numbered', () => {
  test('the item a split makes has the marker look of the one it was split from', async () => {
    const S = `${import.meta.dir}/../playground/public/samples/sample.docx`
    const events: { event: string; data: any }[] = []
    const engine = new Engine((event, data) => events.push({ event, data }))
    await engine.open(Bun.file(S) as unknown as Blob, {})
    await engine.call('docx.start', [])
    const ps = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
    const item = ps.find((p) => p.lst === 'bullet' && p.runs.some((r) => r.t === 'text' && r.text.startsWith('Revenue grew')))!
    expect(item.marker?.s.sz).toBeDefined()
    const [left, right] = [item.runs.map((r) => (r.t === 'text' ? { ...r, text: r.text.slice(0, 7) } : r)), item.runs.map((r) => (r.t === 'text' ? { ...r, text: r.text.slice(7) } : r))]
    const next: Paragraph = { ...item, pid: 990001, from: item.pid, runs: right, edited: true }
    const res = (await engine.call('docx.edit', [{ anchor: item.pid, list: [paraSpec([{ ...item, runs: left, edited: true }]), paraSpec([next])] }])) as EditResult
    // the new item's marker, numbered here for the first time: its look is its paragraph mark's (the size included)
    expect(res.markers[990001]?.s).toEqual(item.marker!.s)
  })
})

describe('what stands around a run is written around it again, whatever kind of run it is', () => {
  const RED = '<w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr>'
  const by = (tag: string, id: number, inner: string) => `<w:${tag} w:id="${id}" w:author="Bob">${inner}</w:${tag}>`
  const fc = (type: string) => `<w:r>${RED}<w:fldChar w:fldCharType="${type}"/></w:r>`
  const field = (instr: string, result: string) => `${fc('begin')}<w:r>${RED}<w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>${fc('separate')}<w:r>${RED}<w:t xml:space="preserve">${result}</w:t></w:r>${fc('end')}`
  const simple = `<w:fldSimple w:instr=" PAGE "><w:r>${RED}<w:t xml:space="preserve">4</w:t></w:r></w:fldSimple>`
  const lead = '<w:r><w:t xml:space="preserve">Page </w:t></w:r>'
  /** the body of a paragraph saved after "!" was typed after its first text: all but that text is as it was */
  const kept = async (inner: string) => expect((await editSave(`<w:p>${lead}${inner}</w:p>`)).xml).toContain(`<w:r><w:t xml:space="preserve">Page !</w:t></w:r>${inner}</w:p>`)

  test('a page number field keeps its format, its cached result and its tracked change, simple or complex', async () => {
    await kept(simple)
    await kept(by('del', 5, simple.replace('<w:t xml:space="preserve">4</w:t>', '<w:delText xml:space="preserve">4</w:delText>')))
    await kept(by('ins', 6, field('PAGE', '4')))
    await kept(field('NUMPAGES \\* roman', 'iv'))
  })

  test('a tracked page break stays in its change, with its format', async () => {
    const br = `<w:r>${RED}<w:br w:type="page"/></w:r>`
    for (const tag of ['ins', 'del']) await kept(`${by(tag, 7, br)}<w:r><w:t xml:space="preserve">after</w:t></w:r>`)
    await kept(by('ins', 8, `<w:r><w:t xml:space="preserve">a</w:t></w:r>${br}<w:r><w:t xml:space="preserve">b</w:t></w:r>`))
  })

  test('a link stays whole around a footnote mark, a field and a line of a table of contents', async () => {
    const note = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>'
    const link = (inner: string) => `<w:hyperlink w:anchor="top">${inner}</w:hyperlink>`
    await kept(link(`<w:r><w:t xml:space="preserve">aa</w:t></w:r>${note}<w:r><w:t xml:space="preserve">bb</w:t></w:r>`))
    await kept(link(simple))
    await kept(link(note))
    await kept(link(`<w:r><w:t xml:space="preserve">Chapter</w:t><w:tab/></w:r>${field('PAGEREF _Toc1 \\h', '3')}`))
  })

  test('a link taken off a selection comes off the objects in it', async () => {
    const note = '<w:r><w:footnoteReference w:id="1"/></w:r>'
    const body = `<w:p><w:hyperlink w:anchor="top"><w:r><w:t xml:space="preserve">aa</w:t></w:r>${note}</w:hyperlink></w:p>`
    const { ps, xml } = await editSave(body, (runs) => runs.map((r) => ({ ...r, lk: undefined, href: undefined })) as Inline[])
    expect(ps[0].runs.map((r) => r.lk)).toEqual(['a:top', 'a:top'])
    expect(xml).not.toContain('hyperlink')
  })

  const sdt = (inner: string, id = 77) => `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`

  test('a page break in a content control does not cut it in two', async () => {
    await kept(sdt('<w:r><w:t xml:space="preserve">a</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t xml:space="preserve">b</w:t></w:r>'))
  })

  test('Enter in a content control, or in a paragraph with a tracked mark, gives no id twice', async () => {
    const events: { event: string; data: any }[] = []
    const engine = new Engine((event, data) => events.push({ event, data }))
    const fmt = '<w:rPr><w:b/><w:rPrChange w:id="12" w:author="Ann"><w:rPr/></w:rPrChange></w:rPr>'
    const mark = '<w:pPr><w:rPr><w:ins w:id="9" w:author="Bob"/></w:rPr></w:pPr>'
    await engine.open(await bareDocx(`<w:p>${mark}${sdt(`<w:r>${fmt}<w:t xml:space="preserve">abcdef</w:t></w:r>`)}${sdt('<w:r><w:t xml:space="preserve">whole</w:t></w:r>', 78)}</w:p>`), {})
    await engine.call('docx.start', [])
    const p = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).find((b): b is Paragraph => b.t === 'p')!
    const [first, whole] = p.runs as (Inline & { t: 'text' })[]
    const a = { ...p, edited: true, runs: [{ ...first, text: 'abc' }] }
    const b = { ...p, edited: true, pid: 1000, from: p.pid, orig: [], runs: [{ ...first, text: 'def' }, whole] }
    await engine.call('docx.edit', [{ anchor: p.pid!, list: [paraSpec([a]), paraSpec([b])] }])
    const save = async () => (await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))).text('word/document.xml')
    const xml = await save()
    const ids = [...xml.matchAll(/<w:id w:val="([^"]*)"/g)].map((m) => m[1])
    // the first half keeps the control's id, the second gets one of its own; the control that went over whole keeps its
    expect(ids).toEqual(['77', '79', '78'])
    for (const tag of ['ins', 'rPrChange']) {
      const of = [...xml.matchAll(new RegExp(`<w:${tag} w:id="([^"]*)"`, 'g'))].map((m) => m[1])
      expect([tag, of.length, new Set(of).size]).toEqual([tag, 2, 2])
    }
    expect(await save()).toBe(xml)
  })

  test('the second write of a paragraph starts from the file, as the first did', async () => {
    const inner = `${by('ins', 6, field('PAGE', '4'))}<w:hyperlink w:anchor="top">${simple}</w:hyperlink>${sdt(`<w:r><w:t xml:space="preserve">a</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t xml:space="preserve">b</w:t></w:r>`)}`
    const events: { event: string; data: any }[] = []
    const engine = new Engine((event, data) => events.push({ event, data }))
    await engine.open(await bareDocx(`<w:p>${lead}${inner}</w:p>`), {})
    await engine.call('docx.start', [])
    let parts = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
    for (const text of ['Page 1', 'Page 2']) {
      const next = parts.map((p, i) => ({ ...p, edited: true, runs: p.runs.map((r, k) => (!i && !k ? { ...r, text } : r)) as Inline[] }))
      const res = (await engine.call('docx.edit', [{ anchor: parts[0].pid!, list: [paraSpec(next)], want: true }])) as EditResult
      parts = res.blocks[parts[0].pid!].filter((b): b is Paragraph => b.t === 'p')
    }
    const xml = await (await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))).text('word/document.xml')
    expect(xml).toContain(`<w:r><w:t xml:space="preserve">Page 2</w:t></w:r>${inner}</w:p>`)
  })
})

describe('what an edited paragraph is written as is what the format allows', () => {
  const by = (tag: string, id: number, inner: string) => `<w:${tag} w:id="${id}" w:author="Bob">${inner}</w:${tag}>`
  const t = (s: string, name = 't') => `<w:r><w:${name} xml:space="preserve">${s}</w:${name}></w:r>`
  const fc = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
  const sdt = (inner: string, id = 7) => `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`
  const link = (inner: string) => `<w:hyperlink w:anchor="top">${inner}</w:hyperlink>`
  const simple = (inner: string) => `<w:fldSimple w:instr=" PAGE ">${inner}</w:fldSimple>`
  const page = `<w:r><w:br w:type="page"/></w:r>`

  async function editor(body: string | Blob, parts: Parameters<typeof bareDocx>[1] = {}) {
    const client = await DocumentClient.open(typeof body === 'string' ? await bareDocx(body, parts) : body, { worker: false })
    const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
    client.on('docx:blocks', (b) => st.blocks.push(...b))
    let meta: any
    client.on('docx:meta', (m) => (meta = m))
    await client.call('docx.start')
    const ed = new DocxEditor(client, st, () => {})
    ed.movesRead(meta)
    let at: Sel | null = null
    ed.input.sel = () => at
    ed.input.readSel = () => null
    const settle = async () => {
      while (ed.busy) await Bun.sleep(0)
    }
    const select = (bi: number, a: number, b = a) => (at = ed.input.lastSel = { a: { pa: String(bi), o: a }, f: { pa: String(bi), o: b } })
    const xml = async () => {
      await settle()
      const all = await (await ZipArchive.open(new BlobSource(await client.call('save')))).text('word/document.xml')
      return all.slice(all.indexOf('<w:body>') + 8, all.indexOf('<w:sectPr'))
    }
    return { client, ed, st, select, settle, xml }
  }
  /** "Z" typed at `o` of the first paragraph: the body saved, which has no problem */
  async function typed(inner: string, o = 0) {
    const x = await editor(`<w:p>${t('Page ')}${inner}</w:p>`)
    opInsert(x.ed, x.select(0, o), 'Z')
    const out = await x.xml()
    expect(problems(out)).toEqual([])
    return out
  }

  test('a change around a control stays around no link and no simple field when a part of the control leaves it', async () => {
    for (const wrap of [(x: string) => sdt(x), (x: string) => `<w:smartTag w:element="x">${x}</w:smartTag>`])
      for (const held of [link(t('link')), simple(t('4'))]) await typed(by('ins', 5, wrap(held + t('tail'))), held.includes('fldSimple') ? 9 : 12)
  })

  test('a deleted simple field accepted or rejected, or changes inside one: the text is what its place says', async () => {
    for (const inner of [by('del', 5, simple(t('4', 'delText'))), simple(by('del', 5, t('4', 'delText'))), simple(by('ins', 5, t('4'))), by('moveFrom', 5, simple(t('4', 'delText')))])
      for (const accept of [true, false]) {
        const x = await editor(`<w:p>${t('Page ')}${inner}${t(' end')}</w:p>`)
        x.select(0, 0)
        expect(x.ed.review(accept, true)).toBe(1)
        const out = await x.xml()
        expect(problems(out)).toEqual([])
        expect(out).not.toMatch(/<w:(ins|del|moveFrom) /)
        const gone = inner.includes('<w:ins ') ? !accept : accept
        expect(out.includes('fldSimple')).toBe(!gone)
      }
  })

  test('a field whose runs are in different changes keeps them until they are accepted or rejected', async () => {
    const begin = `${fc('begin')}<w:r><w:instrText> PAGE </w:instrText></w:r>`
    const fields = [
      begin + by('del', 5, fc('separate') + t('4', 'delText')) + fc('end'),
      begin + fc('separate') + by('del', 5, t('3', 'delText')) + by('ins', 6, t('4')) + fc('end'),
      by('ins', 5, begin) + fc('separate') + t('4') + fc('end'),
      begin + fc('separate') + t('4') + by('ins', 5, fc('end')),
    ]
    for (const f of fields) {
      const out = await typed(f)
      expect(out.replace(/<w:t xml:space="preserve">/g, '<w:t>').match(/<w:(ins|del) /g)?.length).toBe(f.match(/<w:(ins|del) /g)!.length)
      for (const accept of [true, false]) {
        const x = await editor(`<w:p>${t('Page ')}${f}</w:p>`)
        x.select(0, 0)
        expect(x.ed.review(accept, true)).toBeGreaterThan(0)
        const after = await x.xml()
        expect(problems(after)).toEqual([])
        expect(after).not.toMatch(/<w:(ins|del) /)
      }
    }
  })

  test('accept all and reject all act on a tracked page break', async () => {
    for (const [tag, accept, breaks] of [['del', true, 0], ['del', false, 1], ['ins', true, 1], ['ins', false, 0]] as const) {
      const x = await editor(`<w:p>${t('one')}${by(tag, 3, page)}${t('two')}</w:p>`)
      x.select(0, 0)
      expect([tag, accept, x.ed.changeCount()]).toEqual([tag, accept, 1])
      expect(x.ed.review(accept, true)).toBe(1)
      const out = await x.xml()
      expect(problems(out)).toEqual([])
      expect([tag, accept, out.match(/w:type="page"/g)?.length ?? 0, /<w:(ins|del) /.test(out)]).toEqual([tag, accept, breaks, false])
      x.ed.undo()
      expect(await x.xml()).toContain(`<w:${tag} w:id="3"`)
    }
    // the caret at the start of the part after it
    const x = await editor(`<w:p>${t('one')}${by('del', 3, page)}${t('two')}</w:p>`)
    x.select(1, 0)
    expect(x.ed.review(true)).toBe(1)
    expect(await x.xml()).not.toContain('w:br')
  })

  test('a selection formatted over a deleted page number, while suggesting, keeps one of it', async () => {
    const x = await editor(`<w:p>${t('ab')}${simple(by('del', 5, t('4', 'delText')))}${t('cd')}</w:p>`)
    x.ed.setTracking(true)
    x.select(0, 2, 3)
    x.ed.format({ b: true }, { b: true })
    const out = await x.xml()
    expect(problems(out)).toEqual([])
    expect(out.match(/<w:fldSimple /g)?.length).toBe(1)
  })

  test('a link taken off the text on both sides of a page break is taken off the break', async () => {
    const x = await editor(`<w:p>${link(t('a') + page + t('b'))}</w:p>`)
    for (const i of [0, 1]) {
      await x.ed.setLink(null, x.select(i, 0, 1))
      await x.settle()
    }
    expect(await x.xml()).not.toContain('hyperlink')
    // one that is alone in its link stays in it
    expect(await typed(link(page) + t('after'))).toContain(link(page))
  })

  /** the links of the page breaks in the editing copy, each read back the same from the file written */
  async function breakLinks(x: Awaited<ReturnType<typeof editor>>) {
    await x.settle()
    const links = (blocks: Block[]) => (blocks as Paragraph[]).slice(1).map((p) => p.br?.lk ?? '')
    const file = await editor((await x.client.call('save')) as Blob)
    expect(links(x.st.blocks)).toEqual(links(file.st.blocks))
    file.client.destroy()
    return links(x.st.blocks)
  }

  test('undo of a link removed beside page breaks that lost theirs before gives every break its link again', async () => {
    const x = await editor(`<w:p>${link(page + page + t('ef'))}${link(page)}${link(page)}</w:p>`)
    await x.ed.setLink(null, x.select(2, 0, 1))
    expect(await breakLinks(x)).toEqual(['', '', 'a:top', 'a:top'])
    const before = await x.xml()
    const at = { a: { pa: '0', o: 0 }, f: { pa: '2', o: 2 } }
    await x.ed.setLink(null, at)
    expect(await breakLinks(x)).toEqual(['', '', '', ''])
    const after = await x.xml()
    expect(after).not.toContain('hyperlink')
    x.ed.undo()
    expect(await x.xml()).toBe(before)
    x.ed.redo()
    expect(await x.xml()).toBe(after)
  })

  test('a link removed up to a run of the paragraph leaves none on the bare breaks after it, and none comes back', async () => {
    const x = await editor(`<w:p>${link(t('ab') + page + t('cd'))}${link(page)}${link(page)}</w:p>`)
    await x.ed.setLink(null, { a: { pa: '0', o: 0 }, f: { pa: '1', o: 2 } })
    expect(await breakLinks(x)).toEqual(['', '', ''])
    opDelete(x.ed, x.select(0, 0, 1))
    expect(await x.xml()).not.toContain('hyperlink')
    expect(await breakLinks(x)).toEqual(['', '', ''])
  })

  test('the page breaks between a link removed and the text still in it stay in it', async () => {
    const x = await editor(`<w:p>${link(t('ab') + page + page + page + t('cd'))}</w:p>`)
    // (the selection ends after the first break, at the start of an empty part)
    await x.ed.setLink(null, { a: { pa: '0', o: 0 }, f: { pa: '1', o: 0 } })
    expect(await breakLinks(x)).toEqual(['', 'a:top', 'a:top'])
    expect(await x.xml()).toContain('<w:hyperlink w:anchor="top"><w:r><w:br w:type="page"/></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t xml:space="preserve">cd</w:t></w:r></w:hyperlink>')
    // and one set on a selection is given to the linked breaks inside it
    await x.ed.setLink('#end', { a: { pa: '1', o: 0 }, f: { pa: '3', o: 2 } })
    const [first, second, third] = await breakLinks(x)
    expect([first, second === third, second !== 'a:top']).toEqual(['', true, true])
  })

  test('no two content controls of the document have one id: a pasted copy, a text box’s two writings, a header’s', async () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const header = `<w:hdr xmlns:w="${W}"><w:p>${sdt(t('h'), 8)}</w:p></w:hdr>`
    const x = await editor(`<w:p>${sdt(t('abcd'))}</w:p><w:p>${t('other')}</w:p>`, {
      files: { 'word/header1.xml': header },
      rels: `<Relationship Id="rId9" Type="${R}/header" Target="header1.xml"/>`,
    })
    // a run of the control, pasted into the other paragraph with its source
    const [a, b] = x.st.blocks as Paragraph[]
    x.ed.replace(['1'], [{ ...b, runs: [...b.runs, { ...a.runs[0] }], edited: true }], x.select(1, 0))
    const ids = [...(await x.xml()).matchAll(/<w:id w:val="([^"]*)"/g)].map((m) => m[1])
    // (not the header's 8)
    expect(ids).toEqual(['7', '9'])

    // (an id with its mark: written from the control it names)
    const box = (inner: string) => `<mc:AlternateContent><mc:Choice Requires="wps">${inner}</mc:Choice><mc:Fallback>${inner}</mc:Fallback></mc:AlternateContent>`
    const c = (name: string, id: number) => sdt(t('x'), `sdt:${name}:${id}` as unknown as number)
    const numbered = async (body: string, standing = (_: number) => false) => [...(await numberControls(body, standing, async () => [])).matchAll(/<w:id w:val="([^"]*)"/g)].map((m) => m[1])
    // one control written twice (and in a text box's two writings); two controls of one id in the file stay equal
    expect(await numbered(`<w:body>${c('1.0', 7)}${box(c('1.0', 7) + c('2.0', 3))}${c('3.0', 3)}${sdt(t('y'), 3)}</w:body>`)).toEqual(['7', '8', '3', '8', '3', '3', '3'])
    // one the file's own XML still has: the other writing of it is the new one, also where it comes first
    expect(await numbered(`<w:body>${c('4.0', 5)}${sdt(t('y'), 5)}</w:body>`, (pid) => pid === 4)).toEqual(['6', '5'])
    // nothing marked: the same XML
    expect(await numberControls(header, () => false, async () => [])).toBe(header)
  })

  test('two controls of one id in the file keep it; a split and a copy of one get new ids', async () => {
    const x = await editor(`<w:p>${sdt(t('ab'), 0)}</w:p><w:p>${sdt(t('cd'), 0)}</w:p><w:p>${t('plain')}</w:p>`)
    const ids = async () => [...(await x.xml()).matchAll(/<w:id w:val="([^"]*)"/g)].map((m) => m[1])
    opInsert(x.ed, x.select(2, 0), 'Z')
    expect(await ids()).toEqual(['0', '0'])
    opInsert(x.ed, x.select(1, 1), 'Z')
    expect(await ids()).toEqual(['0', '0'])
    opEnter(x.ed, x.select(1, 1))
    expect(await ids()).toEqual(['0', '0', '1'])
    // a run of the first pasted into the last paragraph, with its source
    const blocks = x.st.blocks as Paragraph[]
    x.ed.replace(['3'], [{ ...blocks[3], runs: [...blocks[3].runs, { ...blocks[0].runs[0] }], edited: true }], x.select(3, 0))
    expect(await ids()).toEqual(['0', '0', '1', '2'])
  })

  const complex = (mark: string, result = '7') => {
    const d = mark === 'del' || mark === 'moveFrom'
    const i = d ? 'delInstrText' : 'instrText'
    return `${fc('begin')}<w:r><w:${i} xml:space="preserve"> PAGE </w:${i}></w:r>${fc('separate')}${t(result, d ? 'delText' : 't')}${fc('end')}`
  }
  /** what Word writes: a deleted, an inserted and a moved field, one whose result it updated, a tracked page break */
  const REVIEWED = {
    deleted: by('del', 3, complex('del')),
    inserted: by('ins', 3, complex('ins')),
    updated: `${fc('begin')}<w:r><w:instrText> PAGE </w:instrText></w:r>${fc('separate')}${by('del', 3, t('3', 'delText'))}${by('ins', 4, t('4'))}${fc('end')}`,
    moved: by('moveFrom', 3, complex('moveFrom')) + t(' x ') + by('moveTo', 4, complex('moveTo')),
    break: by('del', 3, page),
  }

  test('a review is undone and done again, for every kind of change, typed in before it or not', async () => {
    for (const [name, inner] of Object.entries(REVIEWED))
      for (const [accept, all, typing] of [[false, true, false], [false, true, true], [false, false, false], [false, false, true], [true, true, false], [true, true, true]] as const) {
        const x = await editor(`<w:p>${t('Page ')}${inner}${t(' of')}</w:p>`)
        const start = await x.xml()
        if (typing) opInsert(x.ed, x.select(0, 1), 'Q')
        const before = await x.xml()
        x.select(0, 0, plen((x.st.blocks[0] as Paragraph).runs as RRun[]))
        // (a selection over the page break: into the part after it)
        if (!all && x.st.blocks.length > 1) x.ed.input.sel = () => ({ a: { pa: '0', o: 0 }, f: { pa: '1', o: 1 } })
        expect(x.ed.review(accept, all)).toBeGreaterThan(0)
        const after = await x.xml()
        const at = `${name} ${accept} ${all} ${typing}`
        x.ed.undo()
        expect([at, await x.xml()]).toEqual([at, before])
        x.ed.redo()
        expect([at, await x.xml()]).toEqual([at, after])
        x.ed.undo()
        await x.settle()
        if (typing) x.ed.undo()
        expect([at, await x.xml()]).toEqual([at, start])
      }
  })

  test('accepted or rejected, a field keeps the result its side had', async () => {
    for (const [accept, result] of [[true, '4'], [false, '3']] as const) {
      for (const inner of [REVIEWED.updated, simple(by('del', 3, t('3', 'delText')) + by('ins', 4, t('4')))]) {
        const x = await editor(`<w:p>${t('Page ')}${inner}</w:p>`)
        x.select(0, 0)
        x.ed.review(accept, true)
        const out = await x.xml()
        expect(problems(out)).toEqual([])
        expect(out).toMatch(new RegExp(`<w:fldSimple w:instr=" PAGE "><w:r><w:t[^>]*>${result}</w:t>`))
        // and still has it after another edit
        opInsert(x.ed, x.select(0, 0), 'Q')
        expect(await x.xml()).toContain(`>${result}</w:t></w:r></w:fldSimple>`)
      }
    }
  })

  test('a tracked page break is a change the caret goes to and decides alone', async () => {
    for (const accept of [true, false]) {
      const x = await editor(`<w:p>${t('one')}${by('del', 3, page)}${by('ins', 4, t('two'))}</w:p>`)
      x.select(0, 0)
      expect(x.ed.changeCount()).toBe(2)
      expect(x.ed.gotoChange(1)).toBe(true)
      expect(x.ed.input.lastSel).toEqual({ a: { pa: '1', o: 0 }, f: { pa: '1', o: 0 } })
      x.ed.input.sel = () => x.ed.input.lastSel
      expect(x.ed.gotoChange(1)).toBe(true)
      expect(x.ed.input.lastSel).toEqual({ a: { pa: '1', o: 0 }, f: { pa: '1', o: 3 } })
      expect(x.ed.gotoChange(-1)).toBe(true)
      expect(x.ed.input.lastSel).toEqual({ a: { pa: '1', o: 0 }, f: { pa: '1', o: 0 } })
      expect(x.ed.review(accept)).toBe(1)
      const out = await x.xml()
      expect(out).toContain('<w:ins w:id="4"')
      expect(out).not.toContain('<w:del ')
      expect(out.includes('w:type="page"')).toBe(!accept)
      expect(x.ed.changeCount()).toBe(1)
    }
  })

  test('in a room, both copies have the undone review, also when the other one has typed since', async () => {
    for (const [name, inner] of Object.entries(REVIEWED))
      for (const accept of [true, false]) {
        const src = await bareDocx(`<w:p>${t('Page ')}${inner}${t(' of')}</w:p><w:p>${t('tail')}</w:p>`)
        const hub = new CollabHub()
        const open = async (user: string) => {
          const x = await editor(src)
          registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
          const collab = startCollab(x.client, { transport: new MemoryTransport(hub, () => 2), room: 'r', user: { name: user } })
          return { ...x, collab }
        }
        const a = await open('a')
        const b = await open('b')
        const settle = async () => {
          for (let i = 0; i < 300; i++) {
            await Bun.sleep(5)
            await Promise.all([a, b].map((x) => x.collab.session.idle()))
            if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
          }
        }
        await settle()
        const before = await b.xml()
        a.select(0, 0)
        a.ed.review(accept, true)
        await settle()
        const at = `${name} ${accept}`
        const after = await a.xml()
        expect([at, await b.xml()]).toEqual([at, after])
        // the undo, and the redo, as the other copy has them
        a.ed.undo()
        await settle()
        expect([at, await a.xml()]).toEqual([at, before])
        expect([at, await b.xml()]).toEqual([at, before])
        a.ed.redo()
        await settle()
        expect([at, await b.xml()]).toEqual([at, after])
        // the other one types elsewhere, then the review is undone: the change is back, in both
        const last = b.st.blocks.length - 1
        opInsert(b.ed, b.select(last, 4), 'Q')
        await settle()
        a.ed.undo()
        await settle()
        expect([at, await a.xml()]).toEqual([at, before.replace('>tail<', '>tailQ<')])
        expect([at, await b.xml()]).toEqual([at, await a.xml()])
        for (const x of [a, b]) x.collab.close()
        for (const x of [a, b]) x.client.destroy()
      }
  })

  test('a tracked change written as a second element, or in a split half, is read back with its id', async () => {
    const x = await editor(`<w:p>${t('ak')}${by('ins', 100, t('bk') + complex('ins') + t('cp'))}</w:p>`)
    // text that is not part of the insertion, typed inside it: the file needs a second element
    x.ed.input.lastSel = x.select(0, 4)
    opInsert(x.ed, x.select(0, 4), 'Q')
    const p = () => x.st.blocks[0] as Paragraph
    x.ed.replace(['0'], [{ ...p(), edited: true, runs: p().runs.map((r) => (r.t === 'text' && r.text === 'Q' ? { ...r, tc: undefined } : r)) }], x.select(0, 5), { want: true })
    const out = await x.xml()
    expect([...out.matchAll(/<w:ins w:id="(\d+)"/g)].length).toBe(2)
    expect(p().runs.filter((r) => r.tc).map((r) => r.tc!.id)).toEqual(p().runs.filter((r) => r.tc).map(() => '100'))
  })

  test('undoing Enter or a page break put in keeps the id of a tracked page break', async () => {
    for (const tag of ['ins', 'del'])
      for (const op of ['enter', 'break'])
        for (const [bi, o] of [[0, 2], [1, 1]]) {
          const x = await editor(`<w:p>${t('one')}${by(tag, 5, page)}${t('two')}</w:p>`)
          const at = x.select(bi, o)
          if (op === 'enter') opEnter(x.ed, at)
          else x.ed.insertPageBreak()
          await x.settle()
          x.ed.undo()
          expect([...(await x.xml()).matchAll(/<w:(?:ins|del) w:id="(\d+)"/g)].map((m) => m[1])).toEqual(['5'])
        }
  })

  test('a field written anew has a result: the one that survives, else 1', async () => {
    const x = await editor(`<w:p>${t('a')}${fc('begin')}<w:r><w:instrText> PAGE </w:instrText></w:r>${fc('separate')}${by('ins', 3, t('4'))}${fc('end')}</w:p>`)
    x.select(0, 0)
    x.ed.review(false, true)
    expect(await x.xml()).toContain('<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>')
  })

  test('deleted text names a page field only where the field is whole', async () => {
    const x = await editor(`<w:p>${t('a')}${fc('begin')}<w:r><w:delInstrText> PAGE </w:delInstrText></w:r>${fc('separate')}${t('4', 'delText')}${t('after')}</w:p>`)
    const runs = (x.st.blocks[0] as Paragraph).runs
    expect(runs.some((r) => r.t === 'field')).toBe(false)
    expect(runs.map((r) => (r.t === 'text' ? r.text : '')).join('')).toBe('a4after')
  })

  test('previous change goes to a tracked page break the caret already stands on', async () => {
    const x = await editor(`<w:p>${t('one')}${by('del', 3, page)}</w:p>`)
    x.select(1, 0)
    expect(x.ed.gotoChange(-1)).toBe(true)
    expect(x.ed.input.lastSel).toEqual({ a: { pa: '1', o: 0 }, f: { pa: '1', o: 0 } })
    x.ed.input.sel = () => x.ed.input.lastSel
    expect(x.ed.gotoChange(-1)).toBe(false)
  })

  /** every attribute of every part of a saved file that still holds a placeholder */
  async function placeholders(client: DocumentClient): Promise<string[]> {
    const zip = await ZipArchive.open(new BlobSource(await client.call('save')))
    const out: string[] = []
    for (const { name } of zip.list().filter((e) => /\.(xml|rels)$/.test(e.name)))
      out.push(...((await zip.text(name)).match(/<[^<>]*\s[\w.:-]+\s*=\s*["'](?:tc|sdt|dp):[^<>]*>/g) ?? []))
    return out
  }

  test('no placeholder is left in a saved part, on whatever element it was; a text spelled like one stays', async () => {
    const said = 'tc:7:100 sdt:3.1:5 w:id="tc:1" w:val="sdt:new"'.replaceAll('"', '&quot;')
    const mark = '<w:pPr><w:rPr><w:ins w:id="9" w:author="Bob"/></w:rPr><w:pPrChange w:id="10" w:author="Bob"><w:pPr/></w:pPrChange></w:pPr>'
    const format = '<w:rPr><w:b/><w:rPrChange w:id="12" w:author="Ann"><w:rPr/></w:rPrChange></w:rPr>'
    // (attributes in single quotes, as some programs write them)
    const quoted = `<w:ins w:author='Bob' w:id='13'>${t('quoted')}${page}<w:r>${format}<w:t>more</w:t></w:r></w:ins>`
    const x = await editor(`<w:p>${mark}${quoted}${sdt(t('abcd'))}</w:p><w:p>${t(said)}</w:p>`)
    opEnter(x.ed, x.select(1, 2))
    await x.settle()
    opEnter(x.ed, x.select(0, 9))
    await x.settle()
    opEnter(x.ed, x.select(0, 3))
    const out = await x.xml()
    expect(await placeholders(x.client)).toEqual([])
    expect(problems(out)).toEqual([])
    expect(out.replace(/<[^>]*>/g, '')).toContain(said)
  })

  test('a control split and a table row made in one save get different ids', async () => {
    const W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"'
    const item = (id: number, inner: string) =>
      `<w:sdt><w:sdtPr><w:id w:val="${id}"/><w15:repeatingSectionItem ${W15}/></w:sdtPr><w:sdtContent><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${inner}</w:p></w:tc></w:tr></w:sdtContent></w:sdt>`
    const table = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:sdt><w:sdtPr><w:id w:val="5"/><w15:repeatingSection ${W15}/></w:sdtPr><w:sdtContent>${item(6, sdt(t('abcd'), 7))}</w:sdtContent></w:sdt></w:tbl>`
    const x = await editor(`<w:p>${t('before')}</w:p>${table}<w:p>${t('after')}</w:p>`)
    const at = (o: number) => (x.ed.input.lastSel = { a: { pa: '1.0.0.0', o }, f: { pa: '1.0.0.0', o } })
    const sel = at(2)
    x.ed.input.sel = () => sel
    opEnter(x.ed, sel)
    await x.settle()
    x.ed.tableOp('rowBelow')
    const out = await x.xml()
    const ids = [...out.matchAll(/<w:id w:val="([^"]*)"/g)].map((m) => m[1])
    expect(ids.length).toBe(5)
    expect(new Set(ids).size).toBe(5)
    expect(await placeholders(x.client)).toEqual([])
  })

  test('a run of any kind that names a link by the operation that made it gets this copy’s id', async () => {
    const hub = new CollabHub()
    const client = await DocumentClient.open(await bareDocx('<w:p/>'), { worker: false })
    const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'r', user: { name: 'a' } })
    const adapter = (collab.session as unknown as { adapter: { res: Map<string, unknown>; resKey: Map<string, string>; remap(x: unknown): unknown; tag(x: unknown): unknown } }).adapter
    adapter.res.set('k', 'r:mine')
    adapter.resKey.set('r:mine', 'k')
    const theirs = { lk: 'r:rId7', lck: 'k' }
    const p = { t: 'p', runs: [{ t: 'ref', ...theirs }, { t: 'field', ...theirs }, { t: 'img', ...theirs }], br: theirs }
    const mine = { lk: 'r:mine', lck: 'k' }
    expect(adapter.remap(p)).toMatchObject({ runs: [mine, mine, mine], br: mine })
    const bare = { lk: 'r:mine' }
    expect(adapter.tag({ t: 'p', runs: [{ t: 'ref', ...bare }], br: bare })).toMatchObject({ runs: [mine], br: mine })
    collab.close()
    client.destroy()
  })

  test('a link retargeted or removed leaves the model as a reader of the written file has it', async () => {
    const note = '<w:r><w:footnoteReference w:id="1"/></w:r>'
    const updated = `${fc('begin')}<w:r><w:instrText> PAGE </w:instrText></w:r>${fc('separate')}${by('del', 5, t('3', 'delText'))}${by('ins', 6, t('4'))}${fc('end')}`
    const model = (blocks: Block[]) =>
      (blocks as Paragraph[]).map((p) => ({ br: p.br && { lk: p.br.lk }, runs: (p.runs as { t: string; lk?: string; href?: string; other?: boolean; result?: string }[]).map(({ t, lk, href, other, result }) => ({ t, lk, href, other, result })) }))
    for (const [body, len] of [
      [`<w:p>${link(t('ab') + note + updated + t('cd'))}</w:p>`, 6],
      [`<w:p>${link(t('ab') + page)}${t('cd')}</w:p>`, 2],
    ] as const)
      for (const url of ['https://example.com/', null]) {
        const x = await editor(body)
        await x.ed.setLink(url, x.select(0, 0, len))
        const out = await x.xml()
        const [read] = (await x.client.direct('docx.convert', [paraSpec(x.st.blocks as Paragraph[])])) as Block[][]
        expect(model(x.st.blocks)).toEqual(model(read))
        // (the update of the page number is still there to accept or reject)
        if (body.includes('PAGE')) expect([out.includes('<w:del '), out.includes('<w:ins '), x.ed.changeCount()]).toEqual([true, true, 1])
        x.client.destroy()
      }
  })
})

// (the writer's own time, as for a table in docx-table-source.test.ts)
test('the time the writer takes over an edited paragraph grows as the paragraph does', async () => {
  const fc = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
  const t = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`
  // a link around a page break, a content control, a tracked footnote mark and a page number, over and over
  const unit = `<w:hyperlink w:anchor="top">${t('a')}<w:r><w:br w:type="page"/></w:r>${t('b')}</w:hyperlink><w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>${t('c')}</w:sdtContent></w:sdt><w:ins w:id="5" w:author="Bob"><w:r><w:footnoteReference w:id="1"/></w:r></w:ins>${fc('begin')}<w:r><w:instrText> PAGE </w:instrText></w:r>${fc('separate')}${t('1')}${fc('end')}`
  const write = async (n: number) => {
    const events: { event: string; data: any }[] = []
    const engine = new Engine((event, data) => events.push({ event, data }))
    await engine.open(await bareDocx(`<w:p>${unit.repeat(n)}</w:p>`), {})
    await engine.call('docx.start', [])
    let parts = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
    let best = Infinity
    for (let i = 0; i < 5; i++) {
      const next = parts.map((p, k) => ({ ...p, edited: true, runs: (k ? p.runs : [{ ...p.runs[0], text: `a${i}` }, ...p.runs.slice(1)]) as Inline[] }))
      const spec = paraSpec(next)
      const from = performance.now()
      const res = (await engine.call('docx.edit', [{ anchor: parts[0].pid!, list: [spec], want: true }])) as EditResult
      await engine.call('save', [])
      best = Math.min(best, performance.now() - from)
      parts = res.blocks[parts[0].pid!].filter((b): b is Paragraph => b.t === 'p')
    }
    return best
  }
  await write(100)
  const small = await write(500)
  // (four times the paragraph: a walk through its runs for every run of them would take sixteen times as long)
  expect(await write(2000)).toBeLessThan(small * 10)
}, 60_000)

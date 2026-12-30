/** What is put over a selection looks like the first character it replaces (#218), and Replace All is one step of Undo (#219) */
import { afterEach, describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Paragraph } from '../src/core/docx/types'
import type { SlideModel } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { findLive } from '../src/react/docx/track'
import { opBackspace, opInsert, opInsertRuns } from '../src/react/edit/input'
import { plen, type RRun, type Sel } from '../src/react/edit/rich'
import { PptxEditor } from '../src/react/pptx/PptxEditor'
import { bareDocx } from './docx-builder'
import { zipOf } from './odt-check'

const clients: DocumentClient[] = []
afterEach(() => clients.splice(0).forEach((c) => c.destroy()))

const sel = (a: number, b: number, pa = '0', end = pa): Sel => ({ a: { pa, o: a }, f: { pa: end, o: b } })

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  const p = (i: number) => st.blocks[i] as Paragraph
  /** each run with what it looks like: b bold, i italic, its size when not 11, its color, link, tracked change */
  const looks = () =>
    st.blocks.map((b) =>
      ((b as Paragraph).runs ?? [])
        .map((r) => (r.t !== 'text' ? '^' : r.text + [r.s.b && '<b>', r.s.i && '<i>', r.s.sz !== 11 && `<${r.s.sz}>`, r.s.color && `<${r.s.color}>`, r.href && '<link>', r.tc && `<${r.tc.k}>`].filter(Boolean).join('')))
        .join('|'),
    )
  const settle = async () => {
    while (ed.busy) await Bun.sleep(1)
  }
  return {
    client,
    st,
    ed,
    looks,
    saved: async (): Promise<string[]> => (await settle(), (await load(await client.call('save'))).looks()),
    /** the matches of `q` in the body, in reading order */
    found: (q: string) => st.blocks.flatMap((b, i) => (b.t === 'p' ? findLive(p(i).runs, q, Infinity).map(([a, to]) => ({ pa: String(i), a, b: to })) : [])),
    type: (s: Sel, text: string) => {
      ed.input.lastSel = s
      opInsert(ed, s, text)
    },
  }
}
const run = (text: string, rPr = '') => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`
const RED = '<w:b/><w:color w:val="FF0000"/><w:sz w:val="32"/>'
const red = '<b><16><#ff0000>'
const RELS = '<Relationship Id="rL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/>'
const link = (text: string, rPr = '') => `<w:hyperlink r:id="rL">${run(text, rPr)}</w:hyperlink>`
const open = async (...paras: string[]) => load(await bareDocx(paras.join(''), { rels: RELS }))
const world = () => open(p(run('see '), run('World', RED), run(' here')))
const picture =
  '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="127000" cy="127000"/><wp:docPr id="1" name="p"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'

describe('what is put over a selection looks like what it replaces (#218)', () => {
  test('typed, a plain paste, Replace; saved, and undone', async () => {
    for (const put of ['type', 'paste', 'replace'] as const) {
      const d = await world()
      if (put === 'type') d.type(sel(4, 9), 'Mars')
      else if (put === 'paste') opInsert(d.ed, sel(4, 9), 'Mars', { label: 'paste' })
      else d.ed.replaceText('0', 4, 9, 'Mars')
      const want = [`see |Mars${red}| here`]
      expect(d.looks()).toEqual(want)
      expect(await d.saved()).toEqual(want)
      d.ed.undo()
      expect(d.looks()).toEqual([`see |World${red}| here`])
    }
  })

  test('several lines pasted, and runs that say nothing of their look', async () => {
    const d = await world()
    d.type(sel(4, 9), 'one\ntwo')
    expect(d.looks()).toEqual([`see |one${red}`, `two${red}| here`])
    const e = await world()
    opInsertRuns(e.ed, sel(4, 9), [[{ t: 'text', text: 'Mars' } as RRun]])
    expect(e.looks()).toEqual([`see |Mars${red}| here`])
  })

  test('selected backwards, over two looks: the first character in reading order', async () => {
    const d = await open(p(run('ab', '<w:b/>'), run('cd', '<w:i/>'), run('ef')))
    d.type(sel(5, 1), 'X')
    expect(d.looks()).toEqual(['aX<b>|f'])
    const e = await open(p(run('ab', '<w:b/>'), run('cd', '<w:i/>')))
    e.type(sel(2, 4), 'X')
    expect(e.looks()).toEqual(['ab<b>|X<i>'])
  })

  test('over several paragraphs: the first one; from its end, the look at the caret', async () => {
    const d = await open(p(run('aa '), run('bb', '<w:b/>')), p(run('cc', '<w:i/>'), run(' dd')))
    d.type(sel(3, 2, '0', '1'), 'X')
    expect(d.looks()).toEqual(['aa |X<b>| dd'])
    const e = await open(p(run('aa', '<w:b/>')), p(run('cc', '<w:i/>'), run(' dd')))
    e.type(sel(2, 2, '0', '1'), 'X')
    expect(e.looks()).toEqual(['aaX<b>| dd'])
  })

  test('in a table cell', async () => {
    const d = await open(`<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${p(run('see '), run('World', RED))}</w:tc></w:tr></w:tbl>`, p())
    d.type(sel(4, 9, '0.0.0.0'), 'Mars')
    expect((d.ed.para('0.0.0.0')!.runs as unknown as { s: { b?: boolean } }[]).map((r) => !!r.s.b)).toEqual([false, true])
  })

  test('a picture first: the text behind it says how it looks', async () => {
    const d = await open(p(run('a '), picture, run('bold', '<w:b/>'), run(' z')))
    d.type(sel(2, 7), 'X')
    expect(d.looks()).toEqual(['a |X<b>| z'])
  })

  test('a link replaced whole: its own look without the link; in part: the link goes on', async () => {
    const whole = await open(p(run('a '), link('site', '<w:b/><w:color w:val="0563C1"/><w:u w:val="single"/>'), run(' z')))
    whole.type(sel(2, 6), 'X')
    expect(whole.looks()).toEqual(['a |X<b>| z'])
    const own = await open(p(run('a '), link('site', '<w:b/>'), run(' z')))
    own.type(sel(2, 6), 'X')
    expect(own.looks()).toEqual(['a |X<b>| z'])
    const part = await open(p(run('a '), link('site', '<w:b/>'), run(' z')))
    part.type(sel(4, 6), 'X')
    expect(part.looks()).toEqual(['a |siX<b><link>| z'])
  })

  test('suggesting: the struck text stays, the new one stands behind it with its look', async () => {
    const d = await world()
    d.ed.setTracking(true)
    d.type(sel(4, 9), 'Mars')
    expect(d.looks()).toEqual([`see |World${red}<del>|Mars${red}<ins>| here`])
  })

  test('text already deleted is not what says the look', async () => {
    const d = await open(p(run('a '), `<w:del w:id="1" w:author="A"><w:r><w:rPr><w:i/></w:rPr><w:delText>old</w:delText></w:r></w:del>`, run('new', '<w:b/>'), run(' z')))
    d.ed.replaceText('0', 2, 8, 'X')
    expect(d.looks()[0]).toStartWith('a |X<b>|')
  })

  test('deleted first and typed after: the same look', async () => {
    const d = await open(p(run('a '), picture, run('bold', '<w:b/>'), run(' z')))
    d.ed.input.lastSel = sel(2, 7)
    d.ed.deleteSelection()
    d.type(sel(2, 2), 'X')
    expect(d.looks()).toEqual(['a |X<b>| z'])
  })
})

describe('Replace All is one step of Undo (#219)', () => {
  const cats = () => open(p(run('cat a')), p(run('cat', RED), run(' cat b')), `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${p(run('c'))}</w:tc></w:tr></w:tbl>`, p(run('cat c')))
  const texts = (d: Awaited<ReturnType<typeof load>>) => d.looks().filter(Boolean)

  test('one Undo takes them all back, one Redo brings them', async () => {
    const d = await cats()
    const was = texts(d)
    d.ed.replaceAll(d.found('cat'), 'dog')
    const now = ['dog a', `dog${red}| dog b`, 'dog c']
    expect(texts(d)).toEqual(now)
    expect(await d.saved().then((x) => x.filter(Boolean))).toEqual(now)
    d.ed.undo()
    expect(texts(d)).toEqual(was)
    expect(d.ed.canUndo).toBe(false)
    d.ed.redo()
    expect(texts(d)).toEqual(now)
  })

  test('more than the steps the history holds', async () => {
    const d = await open(...Array.from({ length: 600 }, (_, i) => p(run(`cat ${i}`))))
    d.ed.replaceAll(d.found('cat'), 'dog')
    expect(d.found('dog')).toHaveLength(600)
    d.ed.undo()
    expect(d.found('cat')).toHaveLength(600)
  })

  test('typing just before, and just after, is a step of its own', async () => {
    const d = await open(p(run('a ')))
    d.type(sel(2, 2), 'cat')
    d.ed.replaceAll(d.found('cat'), 'dog')
    d.type(sel(5, 5), 's')
    d.ed.undo()
    expect(d.looks()).toEqual(['a dog'])
    d.ed.undo()
    expect(d.looks()).toEqual(['a cat'])
    d.type(sel(5, 5), 's')
    d.ed.replaceText('0', 2, 6, 'emu')
    d.ed.undo()
    expect(d.looks()).toEqual(['a cats'])
  })

  test('Replace says where the text put in ends', async () => {
    const d = await open(p(run('cat, cat')))
    expect(d.ed.replaceText('0', 0, 3, 'cats')).toEqual({ pa: '0', o: 4 })
    d.ed.setTracking(true)
    expect(d.ed.replaceText('0', 6, 9, 'dog')).toEqual({ pa: '0', o: 12 })
  })
})

describe('the other ways text is put over a selection (#218)', () => {
  test('composed with an input method', async () => {
    const d = await world()
    const input = d.ed.input as unknown as { onCompStart(): void; onCompEnd(e: { data: string }): void }
    d.ed.input.lastSel = sel(4, 9)
    input.onCompStart()
    input.onCompEnd({ data: 'Mặt' })
    expect(d.looks()).toEqual([`see |Mặt${red}| here`])
  })

  test('autocorrect: what takes the place of several characters looks like the first', async () => {
    const d = await open(p(run('a -', '<w:b/>'), run('- ')))
    d.ed.autoFormat = { links: false, typography: true, lang: 'en' }
    d.ed.input.lastSel = sel(5, 5)
    d.ed.onTyped({ pa: '0', o: 5 }, ' ')
    expect(d.looks()).toEqual(['a –<b>| '])
  })

  test('on a slide: typed, and pasted from elsewhere', async () => {
    const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
    const r = (text: string, rPr = '') => `<a:r><a:rPr lang="en-US"${rPr}/><a:t>${text}</a:t></a:r>`
    const shape = `<p:sp><p:nvSpPr><p:cNvPr id="900" name="L"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5000000" cy="4000000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p>${r('see ')}${r('World', ' b="1" sz="3200"')}${r(' here')}</a:p></p:txBody></p:sp>`
    SAMPLE['ppt/slides/slide1.xml'] = strToU8(strFromU8(SAMPLE['ppt/slides/slide1.xml']).replace('</p:spTree>', `${shape}</p:spTree>`))
    const engine = new Engine(() => {})
    await engine.open(new Blob([zipSync(SAMPLE) as BlobPart]), { name: 'a.pptx' })
    const editor = new PptxEditor({ call: (m: string, ...a: unknown[]) => engine.call(m as 'save', a) } as unknown as DocumentClient)
    const model = (await engine.call('pptx.slide', [0])) as SlideModel
    const el = model.els.find((e) => e.t === 'shape' && e.sid === 900)
    if (el?.t !== 'shape' || !el.text) throw new Error('no box')
    for (const put of ['type', 'paste'] as const) {
      editor.begin(0, 900, el.text)
      const at = sel(4, 9)
      editor.input.lastSel = at
      if (put === 'type') opInsert(editor, at, 'Mars')
      else editor.pasteRich(at, { getData: (t: string) => (t === 'text/html' ? '<p>Mars</p>' : '') } as unknown as DataTransfer)
      const runs = editor.para('0')!.runs as unknown as { text: string; s: { b?: boolean; sz?: number } }[]
      expect(runs.map((x) => [x.text, !!x.s.b, x.s.sz === 32])).toEqual([['see ', false, false], ['Mars', true, true], [' here', false, false]])
      await editor.flush()
    }
  })
})

test('in a room: Replace All reaches the other copy, and one Undo takes all of it back in both (#219)', async () => {
  const body = p(run('cat ', '<w:b/>'), run('cat')) + p(run('a cat'))
  const hub = new CollabHub()
  const join = async (name: string) => {
    const x = await open(body)
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
    return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'r', user: { name } }) }
  }
  const [a, b] = [await join('A'), await join('B')]
  const same = async () => {
    for (let i = 0; i < 1000; i++) {
      await Bun.sleep(2)
      await Promise.all([a, b].map((c) => c.collab.session.idle()))
      if ([a, b].every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && a.collab.session.rev === b.collab.session.rev) return
    }
    throw new Error('did not settle')
  }
  await same()
  const was = a.looks()
  a.ed.replaceAll(a.found('cat'), 'dog')
  await same()
  const now = ['dog <b>|dog', 'a dog']
  expect([a.looks(), b.looks()]).toEqual([now, now])
  a.ed.undo()
  await same()
  expect([a.looks(), b.looks()]).toEqual([was, was])
  a.ed.redo()
  await same()
  expect([a.looks(), b.looks()]).toEqual([now, now])
  for (const x of [a, b]) x.collab.close()
})

describe('runs whose look is not that of the text (#218)', () => {
  const SUP = '<w:vertAlign w:val="superscript"/>'
  const noted = () => open(p(run('word'), `<w:r><w:rPr>${SUP}</w:rPr><w:footnoteReference w:customMarkFollows="1" w:id="1"/></w:r>`, run('*', SUP), run(' next tail')))
  /** the runs of the first paragraph, with what raises, hides or sets them apart */
  const said = (d: Awaited<ReturnType<typeof load>>) =>
    (d.st.blocks[0] as Paragraph).runs.flatMap((r) =>
      r.t === 'text' ? [r.text + [r.s.va && `<${r.s.va}>`, r.s.vanish && '<hidden>', r.s.b && '<b>', r.s.color && `<${r.s.color}>`, /Wingdings|Cambria Math|Symbol/.test(r.s.font ?? '') && '<symbols>', r.ph && '<prompt>', r.fld && '<result>'].filter(Boolean).join('')] : [],
    )
  const savedXml = async (d: Awaited<ReturnType<typeof load>>) => {
    while (d.ed.busy) await Bun.sleep(1)
    return (await (await zipOf(await d.client.call('save'))).text('word/document.xml'))
  }

  test("a note's own mark, selected with its reference, and deleted first", async () => {
    const d = await noted()
    d.type(sel(4, 11), 'X')
    expect(said(d)).toEqual(['wordX tail'])
    const e = await noted()
    e.ed.input.lastSel = sel(6, 6)
    opBackspace(e.ed, sel(6, 6))
    e.type(sel(4, 4), 'X')
    expect(said(e)).toEqual(['wordX next tail'])
  })

  const prompt = (rPr: string) =>
    load_(p(run('Name: '), `<w:sdt><w:sdtPr><w:id w:val="7"/><w:showingPlcHdr/><w:text/></w:sdtPr><w:sdtContent>${run('Type your name', rPr)}</w:sdtContent></w:sdt>`))
  const load_ = async (body: string) => load(await bareDocx(body, { styles: '<w:style w:type="character" w:styleId="PlaceholderText"><w:name w:val="Placeholder Text"/><w:rPr><w:color w:val="808080"/></w:rPr></w:style>' }))

  test.each([
    ['in its style', '<w:rStyle w:val="PlaceholderText"/>'],
    ['gray of its own', '<w:color w:val="808080"/>'],
  ])("a prompt, %s: what is typed over it, all or a part, is not in its look", async (_, rPr) => {
    for (const [from, to, want] of [
      [6, 20, 'Name: Bob'],
      [11, 20, 'Name: Type <#808080><prompt>Bob'],
    ] as const) {
      const d = await prompt(rPr)
      d.type(sel(from, to), 'Bob')
      expect(said(d).join('')).toBe(want)
      const xml = await savedXml(d)
      const typed = xml.split('<w:r>').find((r) => r.includes('Bob'))!
      expect(typed).not.toContain('PlaceholderText')
      expect(typed).not.toContain('808080')
      expect(xml).toContain('<w:sdtContent>')
    }
  })

  test('a prompt alone in its paragraph, typed over', async () => {
    const d = await load_(p(`<w:sdt><w:sdtPr><w:id w:val="7"/><w:showingPlcHdr/></w:sdtPr><w:sdtContent>${run('Type here', '<w:rStyle w:val="PlaceholderText"/>')}</w:sdtContent></w:sdt>`))
    d.type(sel(0, 9), 'Bob')
    expect(said(d)).toEqual(['Bob'])
    expect(await savedXml(d)).not.toContain('<w:rStyle')
  })

  const field = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> DATE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('2024', '<w:b/>')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`

  test("over the start of a field's result: its look, not its place in the field; inside it: still the result", async () => {
    const d = await open(p(run('on '), field, run(' end')))
    const at = (d.st.blocks[0] as Paragraph).runs.findIndex((r) => r.t === 'text' && r.text === '2024')
    const o = plen((d.st.blocks[0] as Paragraph).runs.slice(0, at) as RRun[])
    d.type(sel(o, o + 6), 'X')
    expect(said(d)).toEqual(['on ', 'X<b>', 'end'])
    const e = await open(p(run('on '), field, run(' end')))
    e.type(sel(o + 1, o + 3), 'X')
    expect(said(e)).toEqual(['on ', '2X4<b><result>', ' end'])
  })

  test('hidden text, which the editor does not show, says nothing', async () => {
    const d = await open(p(run('a '), run('secret', '<w:vanish/>'), run(' shown', '<w:b/>')))
    d.type(sel(2, 9), 'X')
    expect(said(d)).toEqual(['a ', 'X<b>'])
  })

  test.each([
    ['a symbol of a symbol font (a ticked box)', '<w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r>'],
    ['an equation', '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>'],
    ["a form's check box", '<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:checkBox><w:checked/></w:checkBox></w:ffData></w:fldChar></w:r><w:r><w:instrText> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'],
    ["a footnote's mark", `<w:r><w:rPr>${SUP}</w:rPr><w:footnoteReference w:id="1"/></w:r>`],
    ['text somebody else deleted', `<w:del w:id="3" w:author="Ann"><w:r><w:rPr><w:i/>${SUP}</w:rPr><w:delText>old</w:delText></w:r></w:del>`],
  ])('%s first in the selection, and alone', async (_, xml) => {
    const d = await open(p(run('a '), xml, run('bold', '<w:b/>'), run(' z')))
    const n = plen((d.st.blocks[0] as Paragraph).runs as RRun[])
    d.type(sel(2, n - 2), 'X')
    expect(said(d).filter((x) => x.startsWith('X'))).toEqual(['X<b>'])
    const e = await open(p(run('a '), xml, run(' z')))
    const m = plen((e.st.blocks[0] as Paragraph).runs as RRun[])
    e.type(sel(2, m - 2), 'X')
    expect(said(e).join('').replace(/old.*>(?= z)/, '')).toBe('a X z')
  })

  test("a link replaced whole leaves its style behind, in the file too", async () => {
    const d = await load(await bareDocx(p(run('a '), link('site', '<w:rStyle w:val="Hyperlink"/>'), run(' z')), { rels: RELS, styles: '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>' }))
    d.type(sel(2, 6), 'X')
    const xml = await savedXml(d)
    expect(xml).not.toContain('Hyperlink')
    expect(d.looks()).toEqual(['a X z'])
  })
})

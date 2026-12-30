/** Protection, forced tracking and digital signatures of a file (#296) */
import { describe, expect, test } from 'bun:test'
import { DocumentClient } from '../src/core/worker/client'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { rebuildZip } from '../src/core/zipwrite'
import type { OpenResult } from '../src/core/worker/protocol'
import type { Block, Inline, Paragraph, Table } from '../src/core/docx/types'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert, opInsertRuns } from '../src/react/edit/input'
import type { RRun, Sel } from '../src/react/edit/rich'
import { bareDocx, para, table, wordPart } from './docx-builder'
import { field, p, run } from './docx-holds'
import { caret, load } from './docx-table-harness'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const withSettings = (inner: string) => bareDocx(para('text'), { files: { 'word/settings.xml': wordPart('settings', inner) }, rels: `<Relationship Id="rIdS" Type="${REL}/settings" Target="settings.xml"/>`, types: '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' })
const infoOf = async (blob: Blob): Promise<OpenResult> => {
  const c = await DocumentClient.open(blob, { worker: false })
  const { info } = c
  c.destroy()
  return info!
}
/** the file with a digital signature as Office writes it (not a valid one: it is not checked) */
async function signed(blob: Blob): Promise<Blob> {
  const zip = await ZipArchive.open(new BlobSource(blob))
  const DS = 'http://schemas.openxmlformats.org/package/2006'
  const rels = (await zip.text('_rels/.rels')).replace('</Relationships>', `<Relationship Id="rIdSig" Type="${DS}/relationships/digital-signature/origin" Target="_xmlsignatures/origin.sigs"/></Relationships>`)
  const types = (await zip.text('[Content_Types].xml')).replace(/<Default /, `<Default Extension="sigs" ContentType="application/vnd.openxmlformats-package.digital-signature-origin"/><Default `).replace('</Types>', '<Override PartName="/_xmlsignatures/sig1.xml" ContentType="application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml"/></Types>')
  return rebuildZip(
    zip,
    new Map([
      ['_rels/.rels', rels],
      ['[Content_Types].xml', types],
      ['_xmlsignatures/origin.sigs', ''],
      ['_xmlsignatures/_rels/origin.sigs.rels', `<Relationships xmlns="${DS}/relationships"><Relationship Id="rId1" Type="${DS}/relationships/digital-signature/signature" Target="sig1.xml"/></Relationships>`],
      ['_xmlsignatures/sig1.xml', '<Signature xmlns="http://www.w3.org/2000/09/xmldsig#"/>'],
    ]),
    blob.type,
  )
}
const names = async (b: Blob) => {
  const zip = await ZipArchive.open(new BlobSource(b))
  return { sig: new OpcPackage(zip).paths().filter((n) => /signature/i.test(n)), rels: await zip.text('_rels/.rels'), types: await zip.text('[Content_Types].xml') }
}

describe('what the settings of a document ask for (#296)', () => {
  test('protection counts when it is enforced', async () => {
    const of = async (attrs: string) => (await infoOf(await withSettings(`<w:documentProtection ${attrs}/>`))).protection
    expect(await of('w:edit="readOnly" w:enforcement="1"')).toEqual({ edit: 'readOnly' })
    expect(await of('w:edit="forms" w:enforcement="true" w:hash="abc=" w:salt="x"')).toEqual({ edit: 'forms', password: true })
    expect(await of('w:edit="comments" w:enforcement="on" w:hashValue="abc="')).toEqual({ edit: 'comments', password: true })
    expect(await of('w:edit="trackedChanges" w:enforcement="1"')).toEqual({ edit: 'trackedChanges' })
    for (const none of ['w:edit="readOnly"', 'w:edit="readOnly" w:enforcement="0"', 'w:edit="none" w:enforcement="1"', 'w:enforcement="1"', 'w:edit="odd" w:enforcement="1"', 'w:formatting="1" w:enforcement="1"']) expect(await of(none)).toBeUndefined()
  })

  test('tracking', async () => {
    expect((await infoOf(await withSettings('<w:trackRevisions/>'))).trackRevisions).toBe(true)
    expect((await infoOf(await withSettings('<w:trackRevisions w:val="0"/>'))).trackRevisions).toBeUndefined()
    expect(await infoOf(await bareDocx(para('a')))).not.toContainAnyKeys(['trackRevisions', 'protection', 'signed'])
  })
})

describe('a digital signature (#296)', () => {
  test('of a document: kept while nothing is changed, taken out with all that belongs to it once something is, and said once', async () => {
    const d = await load(await signed(await bareDocx(para('text'))))
    const said: string[] = []
    d.client.on('warning', (w) => said.push(w.text))
    expect(d.client.info!.signed).toBe(true)
    expect((await names(await d.save())).sig.length).toBe(3)
    expect(said).toEqual([])
    d.ed.input.lastSel = caret('0', 4)
    const p = d.ed.para('0')!
    d.ed.replace(['0'], [{ ...p, runs: [{ t: 'text', text: 'other', s: {} }], edited: true }], caret('0', 5))
    const out = await names(await d.save())
    expect(out.sig).toEqual([])
    expect(out.rels).not.toContain('signature')
    expect(out.rels).toContain('officeDocument')
    expect(out.types).not.toContain('_xmlsignatures')
    await d.save()
    expect(said.length).toBe(1)
    expect(said[0]).toContain('digital signature')
    const print = (c: DocumentClient) => c.call('collab.digest')
    const next = await d.reopen()
    // (two copies of a shared document: this one had the signature, the other was opened without)
    expect(await print(next.client)).toBe(await print(d.client))
    expect(next.client.info!.signed).toBeUndefined()
    next.close()
    d.close()
  })

  test('of a workbook and of a presentation too', async () => {
    for (const [file, edit] of [
      ['sample.xlsx', (c: DocumentClient) => c.call('xlsx.set', 0, [{ r: 0, c: 0, input: 'changed' }])],
      ['sample.pptx', (c: DocumentClient) => c.call('pptx.slides', { op: 'move', from: 0, to: 1 })],
    ] as const) {
      const c = await DocumentClient.open(await signed(new Blob([await Bun.file(`${import.meta.dir}/../playground/public/samples/${file}`).arrayBuffer()])), { worker: false })
      expect(c.info!.signed).toBe(true)
      expect((await names((await c.call('save')) as Blob)).sig.length).toBe(3)
      await edit(c)
      const out = await names((await c.call('save')) as Blob)
      expect([file, out.sig, /_xmlsignatures/.test(out.rels + out.types)]).toEqual([file, [], false])
      c.destroy()
    }
  })
})

const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
const pic = `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="P"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="P"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdP" xmlns:r="${REL}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
const item = (t: string) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${run(t)}</w:p>`
const note = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="2"/></w:r>'
/** pictures, notes, fields, a table, a list, an equation */
const BODY = p(run('One two '), pic, run(' three')) + p(run('note'), note, run(' and '), field('PAGE', run('1')), run(' and '), field('REF x', run('here')), run(' end')) + table([['a', 'b'], ['c', 'd']]) + para('After') + item('first') + item('') + `<w:p>${run('x')}<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>a+b</m:t></m:r></m:oMath>${run('y')}</w:p>` + para('Last')
const mixed = () => bareDocx(BODY, { files: { 'word/media/p.png': PNG as never,
  'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="2">${p(run('n'))}</w:footnote>`),
  'word/numbering.xml': wordPart('numbering', '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>') },
  rels: `<Relationship Id="rIdP" Type="${REL}/image" Target="media/p.png"/><Relationship Id="rIdF" Type="${REL}/footnotes" Target="footnotes.xml"/><Relationship Id="rIdN" Type="${REL}/numbering" Target="numbering.xml"/>`,
  types: '<Default Extension="png" ContentType="image/png"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>' })
/** what a document says: its texts and objects, and how its paragraphs and cells look */
const say = (b: Block): unknown =>
  b.t === 'p'
    ? [b.ps.align, b.lst, b.sid, b.pb, ...b.runs.map((r) => (r.t === 'text' ? [r.text, r.s.b] : [r.t, (r as { w?: number }).w]))]
    : b.t === 'tbl'
      ? b.rows.map((r) => r.cells.map((c) => [c.colSpan, c.rowSpan, c.shd, c.blocks.map(say)]))
      : [b.t]
type Doc = Awaited<ReturnType<typeof load>>
class Data {
  files = []
  private kept = new Map<string, string>()
  setData = (type: string, text: string) => void this.kept.set(type, text)
  getData = (type: string) => this.kept.get(type) ?? ''
}
const clipboard = () => new Data() as unknown as DataTransfer
const span = (a: string, o: number, f: string, e: number): Sel => ({ a: { pa: a, o }, f: { pa: f, o: e } })
const only = async () => {
  const d = await load(await mixed())
  const said: string[] = []
  d.ed.tracking = d.ed.tracksOnly = true
  d.ed.onRefused = (why) => said.push(why)
  return { ...d, said }
}

test('a bookmark stays after Enter at the start of its paragraph and typing over the start of it (#296)', async () => {
  const body = para('above') + '<w:p><w:bookmarkStart w:id="7" w:name="here"/><w:r><w:t>named</w:t></w:r><w:bookmarkEnd w:id="7"/></w:p>' + para('below')
  for (const only of [false, true])
    for (const accept of [false, true]) {
      const d = await load(await bareDocx(body))
      d.ed.tracking = true
      d.ed.tracksOnly = only
      opEnter(d.ed, caret('1'))
      await d.settle()
      opInsert(d.ed, { a: { pa: '0', o: 2 }, f: { pa: '2', o: 2 } }, 'x')
      await d.settle()
      const judge = await d.reopen()
      await judge.ed.reviewAll(accept)
      const saved = await judge.reopen()
      expect(saved.blocks.map((b) => (b.t === 'p' ? [b.runs.map((r) => (r.t === 'text' ? r.text : '')).join(''), b.bm] : b.t))).toEqual(
        accept ? [['abxmed', ['here']], ['below', undefined]] : [['above', undefined], ['named', ['here']], ['below', undefined]],
      )
      for (const x of [saved, judge, d]) x.close()
    }
})

describe('Accept all and Reject all of a protected document, asked for by the host (#296)', () => {
  for (const edit of ['readOnly', 'comments', 'forms', 'trackedChanges'])
    test(edit, async () => {
      const header = wordPart('header', p('<w:ins w:id="9" w:author="Ann"><w:r><w:t>new</w:t></w:r></w:ins>'))
      const file = await bareDocx(para('Text') + `<w:sectPr><w:headerReference w:type="default" r:id="rIdH" xmlns:r="${REL}"/></w:sectPr>`, {
        settings: `<w:documentProtection w:edit="${edit}" w:enforcement="1"/>`,
        files: { 'word/header1.xml': header },
        rels: `<Relationship Id="rIdH" Type="${REL}/header" Target="header1.xml"/>`,
        types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
      })
      const d = await load(file)
      const doc = d.client
      expect((await doc.call('docx.changes', true)).all).toBe(1)
      for (const accept of [true, false]) await expect(doc.call('docx.settle', 'k', accept)).rejects.toThrow('protected')
      expect([(await doc.call('docx.changes', true)).all, await doc.call('dirty')]).toEqual([1, false])
      // (what the viewer's "Edit anyway" says)
      doc.unlocked = true
      expect((await doc.call('docx.settle', 'k', true))?.count).toBe(1)
      expect((await doc.call('docx.changes', true)).all).toBe(0)
      d.close()
    })
})

describe('a document that takes tracked changes only (#296)', () => {
  const cells = span('2.0.0.0', 0, '2.0.1.0', 1)
  /** what of `from` was copied or cut, put in at `to` */
  const carried = async (d: Doc, from: Sel, to: Sel, cut = false) => {
    const data = clipboard()
    if (d.ed.copy(from, data, cut) && cut) opDelete(d.ed, from)
    await d.settle()
    d.ed.pasteRich(to, data)
    await d.settle()
  }
  /** `text` typed at `at`, a letter at a time */
  const typed = async (d: Doc, at: Sel, text: string) => {
    for (const c of text) {
      opInsert(d.ed, at, c)
      d.ed.onTyped((d.ed.input.caret ?? at).a, c)
      await d.settle()
      at = d.ed.input.caret ?? at
    }
  }
  const dragged = (d: Doc, from: Sel, to: Sel['a']) => {
    // (a drag makes its own, which the browser has)
    const own = globalThis.DataTransfer
    globalThis.DataTransfer = Data as unknown as typeof DataTransfer
    ;(d.ed.input as unknown as { move(src: Sel, to: Sel['a'], copy: boolean): void }).move(from, to, false)
    globalThis.DataTransfer = own
  }
  const TAKEN: Record<string, (d: Doc) => unknown> = {
    'text typed': (d) => opInsert(d.ed, caret('0', 3), 'X'),
    'text typed over': (d) => opInsert(d.ed, span('0', 1, '0', 5), 'X'),
    'a picture deleted': (d) => opDelete(d.ed, span('0', 8, '0', 9)),
    'a picture deleted by Backspace': (d) => opBackspace(d.ed, caret('0', 9)),
    'a picture typed over': (d) => opInsert(d.ed, span('0', 6, '0', 11), 'new'),
    ...Object.fromEntries(
      (['rowAbove', 'rowBelow', 'colLeft', 'colRight', 'delRow', 'delCol', 'delTable'] as const).map((k) => [
        `a table changed: ${k}`,
        (d: Doc) => {
          d.ed.input.lastSel = caret('2.0.0.0')
          expect(d.ed.tableOp(k)).toBe(true)
        },
      ]),
    ),
    'a row added by Tab in the last cell': (d) => {
      d.ed.input.lastSel = caret('2.1.1.0')
      d.ed.tab(caret('2.1.1.0'), false)
    },
    'a table put in': (d) => {
      d.ed.input.lastSel = caret('0', 3)
      d.ed.insertTable(2, 2)
    },
    'cells pasted where the table has too few': async (d) => {
      await carried(d, cells, caret('2.1.1.0'))
      expect((d.blocks[2] as Table).rows.map((r) => r.cells.length)).toEqual([3, 3])
    },
    'a picture put in': async (d) => {
      const { rid, path } = (await d.client.call('docx.image', PNG.buffer as ArrayBuffer, 'png')) as { rid: string; path: string }
      opInsertRuns(d.ed, caret('0', 2), [[{ t: 'img', target: path, rid, w: 10, h: 10 } as Inline as RRun]], { label: 'image' })
    },
    'a note deleted': (d) => opDeleteForward(d.ed, caret('1', 4)),
    'fields and a note deleted': (d) => opDelete(d.ed, span('1', 0, '1', 60)),
    'an equation deleted': (d) => opDelete(d.ed, span('6', 0, '6', 3)),
    'text of two paragraphs deleted': (d) => opDelete(d.ed, span('0', 2, '1', 3)),
    'all deleted': (d) => opDelete(d.ed, span('0', 0, '7', 4)),
    'Enter': (d) => opEnter(d.ed, caret('0', 4)),
    'Enter in an empty item': (d) => opEnter(d.ed, caret('5', 0)),
    'Backspace at the start of an item': (d) => opBackspace(d.ed, caret('4', 0)),
    'a link put in': (d) => d.ed.setLink('https://example.com', caret('3', 2)),
    'bold, then typed': (d) => {
      d.ed.input.lastSel = caret('3', 2)
      d.ed.toggle('b')
      opInsert(d.ed, caret('3', 2), 'bold')
    },
    'paragraphs copied, with their list': (d) => carried(d, span('3', 0, '5', 0), caret('0', 3)),
    'a table copied, with the text around it': (d) => carried(d, span('1', 4, '3', 2), caret('7', 2)),
    'cells copied into cells': (d) => carried(d, cells, caret('2.1.0.0')),
    'text cut and pasted': (d) => carried(d, span('0', 1, '0', 4), caret('7', 2), true),
    'paragraphs cut and pasted': (d) => carried(d, span('3', 0, '4', 2), caret('0', 3), true),
    'text dragged': (d) => dragged(d, span('0', 1, '0', 4), { pa: '7', o: 2 }),
    'text dragged into a cell': (d) => dragged(d, span('0', 1, '0', 4), { pa: '2.0.0.0', o: 1 }),
    'paragraphs dragged': (d) => dragged(d, span('3', 0, '4', 2), { pa: '0', o: 3 }),
    'a table deleted with the text around it': (d) => opDelete(d.ed, span('1', 2, '3', 2)),
    'the same typed over': (d) => opInsert(d.ed, span('1', 2, '3', 2), 'x'),
    'text with a table in it dragged': (d) => dragged(d, span('1', 2, '3', 2), { pa: '7', o: 1 }),
    'a table of a page pasted, with fills, a list and widths': (d) => {
      const data = clipboard()
      data.setData('text/html', '<table><colgroup><col width="50"><col width="200"></colgroup><tr><td bgcolor="#ff0000">e</td><td><ul><li>f</li></ul></td></tr></table>')
      d.ed.pasteRich(caret('0', 3), data)
    },
    'an address, quotes and signs changed as they are typed': async (d) => {
      d.ed.autoFormat = { links: true, typography: true, lang: 'en' }
      await typed(d, caret('0', 3), ' www.a.example "q" 1/2 1st ')
      const runs = (d.blocks[0] as Paragraph).runs as Extract<Inline, { t: 'text' }>[]
      expect(runs.filter((r) => r.href).map((r) => [r.text, r.tc?.k])).toEqual([['www.a.example', 'ins']])
      expect(runs.map((r) => r.text).join('')).toContain('“q” ½ 1st ')
      expect(runs.find((r) => r.s?.va)?.text).toBe('st')
    },
    'lines typed into deleted text, with a font of their own': (d) => {
      opDelete(d.ed, span('0', 0, '0', 6))
      d.ed.input.lastSel = caret('0', 3)
      d.ed.setFont('Courier New')
      opInsert(d.ed, caret('0', 3), 'two\nlines')
    },
  }
  for (const [name, act] of Object.entries(TAKEN))
    test(`takes, and gives back when all is rejected: ${name}`, async () => {
      const d = await only()
      const was = d.blocks.map(say)
      const xml = await d.xml()
      await act(d)
      await d.settle()
      expect(d.said).toEqual([])
      expect(await d.xml()).not.toBe(xml)
      // (as another program finds it: from the file)
      const next = await d.reopen()
      expect(next.ed.changeCount()).toBeGreaterThan(0)
      await next.ed.reviewAll(false)
      const end = await next.reopen()
      expect(end.blocks.map(say)).toEqual(was)
      for (const x of [d, next, end]) x.close()
    })

  const NOT: Record<string, [Sel, (d: Doc) => unknown]> = {
    'cells merged': [cells, (d) => d.ed.mergeCells()],
    'a cell filled': [cells, (d) => d.ed.setCellShade('#ff0000')],
    'cell borders': [cells, (d) => d.ed.setCellBorders('all')],
    'cell alignment': [cells, (d) => d.ed.setCellVAlign('bottom')],
    'columns alike': [cells, (d) => d.ed.distributeColumns()],
    'a column edge dragged': [caret('0'), (d) => d.ed.setColumnWidths(2, [100, 200])],
    'a page break': [caret('0', 3), (d) => d.ed.insertPageBreak()],
    'bold': [span('0', 0, '0', 3), (d) => d.ed.toggle('b')],
    'a size': [span('0', 0, '0', 3), (d) => d.ed.setSize(20)],
    'the format cleared': [span('0', 0, '0', 3), (d) => d.ed.clearFormat()],
    'alignment': [caret('0', 3), (d) => d.ed.setPara({ align: 'center' }, { align: 'center' })],
    'a style': [caret('0', 3), (d) => d.ed.applyCanon('h1')],
    'a style updated': [span('0', 0, '0', 3), (d) => d.ed.updateStyle('@h1')],
    'a list': [caret('0', 3), (d) => d.ed.toggleList('bullet')],
    'a list set by the host': [caret('4', 1), (d) => d.ed.setList(null)],
    'a size by a key': [span('0', 0, '0', 3), (d) => d.ed.growFont(1)],
    'the line spacing': [caret('0', 3), (d) => d.ed.setPara({ line: 2 }, { line: 2, lineRule: 'auto' })],
    'a format carried by keys': [
      caret('3', 1),
      (d) => {
        d.ed.copyKeyFormat()
        d.ed.input.lastSel = span('0', 0, '0', 3)
        d.ed.pasteKeyFormat()
      },
    ],
    'what the Paragraph dialog sets': [caret('0', 3), (d) => d.ed.setShape(d.ed.paraShape()!.paras, { before: 7, left: 30, first: -12 })],
    'space added before a paragraph': [caret('0', 3), (d) => d.ed.toggleSpace('before')],
    'space added after one': [caret('0', 3), (d) => d.ed.toggleSpace('after')],
    'an indent': [caret('0', 3), (d) => d.ed.indent(1)],
    'a link on text': [span('0', 0, '0', 3), (d) => d.ed.setLink('https://example.com')],
    'a picture resized': [span('0', 8, '0', 9), (d) => d.ed.resizeImage(0.5)],
    'a picture dragged': [span('0', 8, '0', 9), (d) => d.ed.setImageSize(20, 20)],
    'alternative text': [span('0', 8, '0', 9), (d) => d.ed.setAltText('a dot')],
    'another picture': [span('0', 8, '0', 9), (d) => d.ed.replaceImage(new Blob([PNG], { type: 'image/png' }))],
    'the page': [caret('0'), (d) => d.ed.setPage({ mt: 10 })],
    'a header': [caret('0'), (d) => d.ed.setHeaderFooter({ titlePg: true })],
    'tracking off': [caret('0'), (d) => d.ed.setTracking(false)],
    'changes accepted': [caret('0'), (d) => d.ed.review(true, true)],
    'all changes accepted': [caret('0'), (d) => d.ed.reviewAll(true)],
    'all changes rejected': [caret('0'), (d) => d.ed.reviewAll(false)],
    'a list that starts again': [caret('5', 0), (d) => d.ed.restartList()],
  }
  for (const [name, [at, act]] of Object.entries(NOT))
    test(`does not take: ${name}`, async () => {
      const d = await only()
      const was = await d.save()
      d.ed.input.lastSel = at
      await act(d)
      await d.settle()
      expect([...new Set(d.said)]).toEqual(['untracked'])
      expect(d.ed.canUndo).toBe(false)
      expect(d.ed.tracking).toBe(true)
      expect(Buffer.from(await (await d.save()).arrayBuffer()).equals(Buffer.from(await was.arrayBuffer()))).toBe(true)
      d.close()
    })
})

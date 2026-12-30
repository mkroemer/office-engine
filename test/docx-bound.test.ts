/** Content controls bound to a document property or to custom XML: the value counts, and what is typed is written there (#602) */
import { afterEach, describe, expect, test } from 'bun:test'
import { docxToText } from '../src/react/file/text'
import type { Block, HeaderFooters, Table } from '../src/core/docx/types'
import { DocxDocument } from '../src/core/docx/parser'
import { saveDocx } from '../src/core/docx/writer'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { bareDocx, wordPart, type DocxParts } from './docx-builder'
import { clients, openBlob, p, run } from './docx-holds'

afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const CORE = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties'
const ITEM = '{11111111-2222-3333-4444-555555555555}'
const CORE_ITEM = '{6C3C8BC8-F283-45AE-878A-BAB7291924A1}'

const control = (binding: string, content: string, pr = '<w:text/>') => `<w:sdt><w:sdtPr><w:id w:val="42"/>${binding}${pr}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`
const xmlBinding = (xpath: string, prefixes = '', id = ITEM) => `<w:dataBinding ${prefixes ? `w:prefixMappings="${prefixes}" ` : ''}w:xpath="${xpath}" w:storeItemID="${id}"/>`
const TITLE = xmlBinding('/ns1:coreProperties[1]/ns0:title[1]', `xmlns:ns0='http://purl.org/dc/elements/1.1/' xmlns:ns1='${CORE}' `, CORE_ITEM)
const CLIENT = xmlBinding('/data[1]/client[1]')

interface Values {
  title?: string
  data?: string
  parts?: DocxParts
}
/** a document with a title among its properties and a custom XML part */
const file = (body: string, { title = '<dc:title>Report 2025</dc:title>', data = '<data><client>North Ltd</client></data>', parts = {} }: Values = {}) =>
  bareDocx(body, {
    ...parts,
    files: {
      '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`,
      'docProps/core.xml': `<cp:coreProperties xmlns:cp="${CORE}" xmlns:dc="http://purl.org/dc/elements/1.1/">${title}</cp:coreProperties>`,
      'customXml/item1.xml': data,
      'customXml/itemProps1.xml': `<ds:datastoreItem ds:itemID="${ITEM}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>`,
      'customXml/_rels/item1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/customXmlProps" Target="itemProps1.xml"/></Relationships>`,
      ...parts.files,
    },
    rels: `<Relationship Id="rIdX" Type="${R}/customXml" Target="../customXml/item1.xml"/>${parts.rels ?? ''}`,
    types: `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>${parts.types ?? ''}`,
  })
const open = async (body: string, values?: Values) => {
  const x = await openBlob(await file(body, values))
  const saved = async () => {
    const blob = (await x.client.call('save')) as Blob
    const zip = await ZipArchive.open(new BlobSource(blob))
    const [core, item, doc] = await Promise.all(['docProps/core.xml', 'customXml/item1.xml', 'word/document.xml'].map((n) => zip.text(n)))
    return { blob, zip, title: /<dc:title[^>]*>([^<]*)</.exec(core)?.[1], core, item, body: doc }
  }
  return { ...x, saved, shown: () => docxToText(x.st.blocks).trimEnd() }
}

describe('a bound control shows its value (#602)', () => {
  test('of a property and of custom XML, whatever text the file left in it, in the look of that text', async () => {
    const x = await open(p(run('For '), control(CLIENT, run('Nobody', '<w:b/>') + run(' Ltd')), run('.')) + control(TITLE, p(run('Old title'))), { data: '<data><client>South &amp; Co</client></data>' })
    expect(x.shown()).toBe('For South & Co.\nReport 2025')
    expect(x.para().runs.map((r) => (r.t === 'text' ? [r.text, !!r.s.b] : r.t))).toEqual([['For ', false], ['South & Co', true], ['.', false]])
    // a file that is only opened is saved as it was
    expect((await x.saved()).body).toContain('Nobody')
  })

  test('in place of its prompt, in a table and a header', async () => {
    const header = wordPart('hdr', p(control(TITLE, run('Old'))))
    const x = await open(
      p(control(CLIENT, run('Click here', '<w:rStyle w:val="Prompt"/>'), '<w:showingPlcHdr/><w:text/>')) + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${p(control(CLIENT, run('Old')))}</w:tc></w:tr></w:tbl>` + p(run('end')),
      { parts: { sectPr: '<w:headerReference w:type="default" r:id="rIdH"/>', files: { 'word/header1.xml': header }, rels: `<Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/>`, types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' } },
    )
    expect(x.shown()).toBe('North Ltd\nNorth Ltd\nend')
    const { headers } = (await x.client.call('docx.hf', {})) as { headers: HeaderFooters }
    expect(docxToText(headers.header!).trim()).toBe('Report 2025')
  })

  test('in a text box, in both forms the file has of it; what is typed beside the box leaves them', async () => {
    const inside = () => `<w:txbxContent>${p(control(CLIENT, run('Old')))}</w:txbxContent>`
    const box = `<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="1270000" cy="635000"/><wp:docPr id="1" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx>${inside()}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape style="width:100pt;height:50pt"><v:textbox>${inside()}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>`
    const x = await open(p(run('a '), box, run(' b')))
    const shape = x.para().runs.find((r) => r.t === 'box')
    expect(shape?.t === 'box' && docxToText(shape.blocks).trim()).toBe('North Ltd')
    await x.type('X', 0)
    const s = await x.saved()
    expect(s.body.match(/North Ltd/g)).toHaveLength(2)
    expect([s.body.includes('Old'), s.body.includes('Xa '), s.item]).toEqual([false, true, '<data><client>North Ltd</client></data>'])
  })

  test('with the names of a namespace, an attribute, the second of several, a text() at the end', async () => {
    const data = '<d xmlns="urn:x" xmlns:q="urn:q" kind="lease"><c>one</c><q:c>other</q:c><c>two</c></d>'
    const pre = "xmlns:a='urn:x' xmlns:b='urn:q'"
    const of = async (xpath: string, prefixes = pre) => (await open(p(control(xmlBinding(xpath, prefixes), run('Old'))), { data })).shown()
    expect(await of('/a:d[1]/a:c[2]')).toBe('two')
    expect(await of('/a:d/b:c')).toBe('other')
    expect(await of('/a:d[1]/@kind')).toBe('lease')
    expect(await of('/a:d[1]/a:c[1]/text()')).toBe('one')
    expect(await of('/z:d[1]/z:c[1]', '')).toBe('one')
    // no such place, one of another form, one that holds elements: the text stays
    for (const no of ['/d[1]/c[1]', '/a:d[1]/a:c[3]', '/a:d[1]', '//a:c', '/a:d/a:c[@x="1"]', '', '/', 'a:d', '/a:d[1]/a:c[999999999]']) expect(await of(no)).toBe('Old')
  })

  test('the text stays where the value is empty, the part is not there or is broken, or the control is no plain text', async () => {
    const x = (body: string, v?: Values) => open(body, v).then((d) => d.shown())
    expect(await x(p(control(CLIENT, run('Old'))), { data: '<data><client/></data>' })).toBe('Old')
    expect(await x(p(control(CLIENT, run('Old'))), { data: '<data><client>North' })).toBe('North')
    expect(await x(p(control(CLIENT, run('Old'))), { data: 'none' })).toBe('Old')
    expect(await x(p(control(xmlBinding('/data[1]/client[1]', '', '{0}'), run('Old'))))).toBe('Old')
    expect(await x(p(control(CLIENT, run('1 May'), '<w:date/>')))).toBe('1 May')
    expect(await x(p(control(CLIENT, run('Old'), '')))).toBe('Old')
  })

  test('around a table cell, or a row of one cell; in a link and in an insertion, which stay around it', async () => {
    const cell = (...paras: string[]) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paras.join('')}</w:tc>`
    const row = (inside: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${inside}</w:tbl>`
    const bold = run('Old', '<w:b/>')
    const cells = async (inside: string) => {
      const x = await open(row(inside) + p(run('end')))
      return (x.st.blocks[0] as Table).rows[0].cells.map((c) => docxToText(c.blocks).trim())
    }
    expect(await cells(`<w:tr>${control(CLIENT, cell(p(bold)))}${cell(p(run('b')))}</w:tr>`)).toEqual(['North Ltd', 'b'])
    expect(await cells(`<w:tr>${control(CLIENT, cell(p(bold), p(run('more'))))}</w:tr>`)).toEqual(['North Ltd'])
    expect(await cells(control(CLIENT, `<w:tr>${cell(p(bold))}</w:tr>`))).toEqual(['North Ltd'])
    // (around two cells it is no single value)
    expect(await cells(control(CLIENT, `<w:tr>${cell(p(bold))}${cell(p(run('b')))}</w:tr>`))).toEqual(['Old', 'b'])
    const x = await open(p(control(CLIENT, `<w:hyperlink r:id="rIdL">${bold}</w:hyperlink>`), run('|'), control(CLIENT, `<w:ins w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z">${bold}</w:ins>`)), { parts: { rels: `<Relationship Id="rIdL" Type="${R}/hyperlink" Target="https://a.example/" TargetMode="External"/>` } })
    expect(x.para().runs.map((r) => r.t === 'text' && [r.text, !!r.s.b, r.href, r.tc?.k])).toEqual([['North Ltd', true, 'https://a.example/', undefined], ['|', false, undefined, undefined], ['North Ltd', true, undefined, 'ins']])
  })

  test('in a footnote', async () => {
    const x = await open(p(run('a'), '<w:r><w:footnoteReference w:id="1"/></w:r>'), { parts: {
      files: { 'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="1">${p(control(CLIENT, run('Old')))}</w:footnote>`) },
      rels: `<Relationship Id="rIdF" Type="${R}/footnotes" Target="footnotes.xml"/>`,
      types: '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
    } })
    const { foot } = (await x.client.call('docx.notes')) as { foot: Map<string, Block[]> }
    expect(docxToText(foot.get('1')!)).toContain('North Ltd')
  })

  test('what is put in controls has a limit: the ones after it keep their text', async () => {
    const value = 'v'.repeat(100_000)
    const x = await open(p(control(CLIENT, run('Old'))).repeat(200) + p(run('end')), { data: `<data><client>${value}</client></data>` })
    const texts = x.st.blocks.map((_, i) => x.text(i))
    expect([texts.filter((t) => t === value).length, texts.filter((t) => t === 'Old').length]).toEqual([40, 160])
    // (those are no text that was typed)
    await x.type('X', 0, 0, 200)
    expect((await x.saved()).item).toBe(`<data><client>${value}</client></data>`)
  })

  test('a header the file names but does not have keeps nothing from opening', async () => {
    const x = await open(p(control(CLIENT, run('Old'))), { parts: { sectPr: '<w:headerReference w:type="default" r:id="rIdH"/>', rels: `<Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/>` } })
    expect(x.shown()).toBe('North Ltd')
  })

  test('a line break is one where the control takes several lines, else a space', async () => {
    const data = '<data><client>North\nLtd</client></data>'
    expect((await open(p(control(CLIENT, run('Old'))), { data })).shown()).toBe('North Ltd')
    expect((await open(p(control(CLIENT, run('Old'), '<w:text w:multiLine="1"/>')), { data })).text()).toBe('North\nLtd')
  })
})

describe('what is typed in a bound control is saved in its place (#602)', () => {
  const BODY = p(control(TITLE, run('Report 2025'))) + p(run('For '), control(CLIENT, run('North Ltd')), run(' only'))

  test('the case of the report: a title and a client', async () => {
    const x = await open(BODY)
    await x.over('2025', '2026', 0)
    await x.over('North', 'Northern & <Co>', 1)
    const s = await x.saved()
    expect(s.title).toBe('Report 2026')
    expect(s.item).toBe('<data><client>Northern &amp; &lt;Co&gt; Ltd</client></data>')
    expect((await openBlob(s.blob)).text(1)).toBe('For Northern & <Co> Ltd only')
    // taken back: the file has what it had
    x.ed.undo()
    x.ed.undo()
    await x.settle()
    const back = await x.saved()
    expect([back.title, back.item]).toEqual(['Report 2025', '<data><client>North Ltd</client></data>'])
  })

  test('only that: text typed elsewhere, or beside it, changes no value', async () => {
    const x = await open(BODY, { data: '<!-- a --><data><client><![CDATA[North Ltd]]></client> <b/></data>' })
    await x.type('X', x.end(1), x.end(1), 1)
    const s = await x.saved()
    expect(s.title).toBe('Report 2025')
    expect(s.item).toBe('<!-- a --><data><client><![CDATA[North Ltd]]></client> <b/></data>')
  })

  test('the other controls of the same value show it in the saved file, in the header too', async () => {
    const header = wordPart('hdr', p(control(TITLE, run('Report 2025'))))
    const x = await open(BODY + p(control(TITLE, run('Report 2025', '<w:b/>'))), {
      parts: { sectPr: '<w:headerReference w:type="default" r:id="rIdH"/>', files: { 'word/header1.xml': header }, rels: `<Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/>`, types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' },
    })
    await x.over('2025', '2026', 2)
    const s = await x.saved()
    expect(s.title).toBe('Report 2026')
    expect(s.body.match(/Report 2026/g)).toHaveLength(2)
    expect(s.body).not.toContain('Report 2025')
    expect(await s.zip.text('word/header1.xml')).toContain('Report 2026')
  })

  test('a property the file does not have yet is added; an element of custom XML is not', async () => {
    const x = await open(BODY, { title: '', data: '<data/>' })
    await x.over('2025', '2026', 0)
    await x.over('North', 'South', 1)
    const s = await x.saved()
    expect(s.core).toContain('<dc:title>Report 2026</dc:title></cp:coreProperties>')
    expect(s.item).toBe('<data/>')
  })

  test('an attribute, a text that is all deleted, a tracked change', async () => {
    const data = '<data kind="a&amp;b"><client>North Ltd</client></data>'
    const x = await open(p(control(xmlBinding('/data[1]/@kind'), run('a&amp;b')), run('|'), control(CLIENT, run('North Ltd'))), { data })
    await x.over('a&b', 'c"d')
    x.ed.setTracking(true)
    await x.over('North', 'South')
    expect((await x.saved()).item).toBe('<data kind="c&quot;d"><client>South Ltd</client></data>')
    x.ed.setTracking(false)
    const y = await open(p(run('a'), control(CLIENT, run('North Ltd')), run('b')))
    await y.over('orth Ltd', '')
    await y.over('N', '')
    // (the control goes with its last character, and its value stays)
    const s = await y.saved()
    expect([s.body.includes('dataBinding'), s.item]).toEqual([false, '<data><client>North Ltd</client></data>'])
  })

  test('Enter in one: no text is lost; the second half is bound no more', async () => {
    // (also where the file gives its controls no id, and where what is before the caret is new)
    for (const noId of [false, true]) {
      const body = p(run('A '), control(CLIENT, run('North Ltd')), run(' B')) + p(control(CLIENT, run('North Ltd')))
      const x = await open(noId ? body.replaceAll('<w:id w:val="42"/>', '') : body)
      await x.enter(8)
      const s = await x.saved()
      expect(s.item).toBe('<data><client>North </client></data>')
      expect(s.body.match(/dataBinding/g)).toHaveLength(2)
      expect(s.body).not.toContain('oe-of')
      const again = await openBlob(s.blob)
      expect([again.text(0), again.text(1), again.text(2)]).toEqual(['A North ', 'Ltd B', 'North '])
      // typed on in both halves
      await x.type('!', 3, 3, 1)
      const t = await openBlob((await x.saved()).blob)
      expect([t.text(0), t.text(1)]).toEqual(['A North ', 'Ltd! B'])
    }
    const x = await open(p(run('A '), control(CLIENT, run('North Ltd')), run(' B')))
    await x.type('New', 3)
    await x.erase(2, 3)
    await x.enter(5)
    const s = await openBlob((await x.saved()).blob)
    expect([s.text(0), s.text(1)]).toEqual([x.text(0), x.text(1)])
  })

  test('where only tracked changes are taken, half of a value and a copy of a part are no values (#296)', async () => {
    const body = p(run('A '), control(CLIENT, run('North Ltd')), run(' B')) + p(control(CLIENT, run('North Ltd'))) + p(run('z'))
    const parts = { settings: '<w:documentProtection w:edit="trackedChanges" w:enforcement="1"/>' }
    const suggesting = async (values: Values = {}, text = body) => {
      const x = await open(text, { parts, ...values })
      x.ed.tracking = x.ed.tracksOnly = true
      return x
    }
    const bindings = (xml: string) => xml.match(/dataBinding/g)?.length
    // split by Enter: the other control and the value are as they were
    const x = await suggesting()
    await x.enter(8)
    const s = await x.saved()
    expect([s.item, bindings(s.body), (await openBlob(s.blob)).text(2)]).toEqual(['<data><client>North Ltd</client></data>', 1, 'North Ltd'])
    // a part copied
    const y = await suggesting()
    const data = new Map<string, string>()
    const clip = { files: [], setData: (k: string, v: string) => data.set(k, v), getData: (k: string) => data.get(k) ?? '' } as unknown as DataTransfer
    y.ed.copy({ a: { pa: '0', o: 2 }, f: { pa: '0', o: 7 } }, clip, false)
    y.ed.pasteRich({ a: { pa: '2', o: 0 }, f: { pa: '2', o: 0 } }, clip)
    const t = await y.saved()
    expect([t.item, bindings(t.body), (await openBlob(t.blob)).text(2)]).toEqual(['<data><client>North Ltd</client></data>', 2, 'Northz'])
    // typed in, over it or in one without a value: that is one
    for (const [value, a, b] of [['North Ltd', 7, 7], ['North Ltd', 2, 11], ['', 2, 2]] as const) {
      const z = await suggesting({ data: `<data><client>${value}</client></data>` }, value ? body : p(run('A '), control(CLIENT, run('Name'), '<w:showingPlcHdr/><w:text/>')))
      await z.type('New', a, value ? b : 6)
      expect((await z.saved()).item).toBe(`<data><client>${value.slice(0, a - 2)}New${value.slice(b - 2)}</client></data>`)
    }
  })

  test('Enter in one that stands around a paragraph: its value has the line break, its paragraphs stay', async () => {
    for (const [pr, value] of [['<w:text/>', 'North  Ltd'], ['<w:text w:multiLine="1"/>', 'North \nLtd']]) {
      const x = await open(control(CLIENT, p(run('North Ltd')), pr) + p(run('z')))
      await x.enter(6)
      const s = await x.saved()
      expect(s.item).toBe(`<data><client>${value}</client></data>`)
      const again = await openBlob(s.blob)
      expect([again.text(0), again.text(1), again.text(2)]).toEqual(['North ', 'Ltd', 'z'])
    }
  })

  test('two controls given different texts: the first one counts, the other keeps its text', async () => {
    const x = await open(p(control(CLIENT, run('North Ltd'))) + p(control(CLIENT, run('North Ltd'))) + p(control(CLIENT, run('North Ltd'))))
    await x.over('North', 'South', 0)
    await x.over('North', 'West', 1)
    const s = await x.saved()
    expect(s.item).toBe('<data><client>South Ltd</client></data>')
    const again = await openBlob(s.blob)
    expect([0, 1, 2].map((i) => again.text(i))).toEqual(['South Ltd', 'West Ltd', 'South Ltd'])
  })

  test('a text put in a control of a header is the one that shows and is saved', async () => {
    // (the dialog writes a header anew today; one that keeps its controls puts its XML in the part like this)
    const header = (title: string) => wordPart('hdr', p(control(TITLE, run(title)), run(' - '), control(CLIENT, run('Old'))))
    const pkg = async (blob: Blob) => new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
    const src = await pkg(await file(p(control(TITLE, run('Old title'))), {
      parts: { sectPr: '<w:headerReference w:type="default" r:id="rIdH"/>', files: { 'word/header1.xml': header('Old title') }, rels: `<Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/>`, types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' },
    }))
    const doc = await DocxDocument.open(src, 'word/document.xml')
    await doc.stream({ onMeta() {}, onBlocks() {} } as never)
    const shown = async () => docxToText((await doc.headerFooter('rIdH'))!).trim()
    expect(await shown()).toBe('Report 2025 - North Ltd')
    doc.pkg.setPart('word/header1.xml', header('Report 2030'))
    doc.markEdited()
    doc.sectTouched = true
    expect(await shown()).toBe('Report 2030 - North Ltd')
    const saved = await pkg(await saveDocx(doc))
    expect([/<dc:title>([^<]*)/.exec(await saved.text('docProps/core.xml'))?.[1], (await saved.text('word/document.xml')).includes('Report 2030')]).toEqual(['Report 2030', true])
    expect(await saved.text('word/header1.xml')).toContain('Report 2030')
    // (put back: it shows the value)
    doc.pkg.setPart('word/header1.xml', header('Old title'))
    expect(await shown()).toBe('Report 2025 - North Ltd')
  })

  test('many controls of a large part: opened and saved in reasonable time', async () => {
    const n = 4000
    const body = Array.from({ length: n }, (_, i) => p(control(xmlBinding(`/data[1]/row[${i + 1}]`), run('Old')))).join('')
    const from = performance.now()
    const x = await open(body, { data: `<data>${Array.from({ length: n }, (_, i) => `<row>r${i}</row>`).join('')}</data>` })
    expect(x.text(n - 1)).toBe(`r${n - 1}`)
    await x.over('r7', 'seven', 7)
    expect((await x.saved()).item).toContain('<row>r6</row><row>seven</row><row>r8</row>')
    expect(performance.now() - from).toBeLessThan(8000)
  })
})

test('thousands of controls without a content are gone through once, not once each', async () => {
  const f = await file(`<w:p>${'<w:sdt><w:sdtPr/></w:sdt>'.repeat(40_000)}${control(CLIENT, run('x'))}</w:p>`)
  const t = performance.now()
  const x = await openBlob(f)
  expect(performance.now() - t).toBeLessThan(5000)
  expect(docxToText(x.st.blocks)).toContain('North Ltd')
}, 60_000)

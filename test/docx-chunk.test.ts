/** Files embedded whole in a document (`w:altChunk`): read into it when it opens (#328) */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Paragraph, Table } from '../src/core/docx/types'
import { CHUNK_LIMITS } from '../src/core/limits'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { docxToText } from '../src/react/file/text'
import { bareDocx, item, listParts, para, table, wordPart, type DocxParts } from './docx-builder'
import { clients, openBlob } from './docx-holds'
import { problems } from './docx-valid'

afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
const chunk = (id = 'rId5') => `<w:altChunk r:id="${id}"/>`
const page = (body: string, head = '') => `<!DOCTYPE html><html><head><meta charset="utf-8">${head}</head><body>${body}</body></html>`

type File = [name: string, data: string | Uint8Array, type: string]
const embedded = (files: File[], more: DocxParts = {}): DocxParts => ({
  ...more,
  files: { ...more.files, ...Object.fromEntries(files.map(([n, d]) => [`word/${n}`, d])) },
  rels: (more.rels ?? '') + files.map(([n], i) => `<Relationship Id="rId${5 + i}" Type="${REL}/aFChunk" Target="${n}"/>`).join(''),
  types: (more.types ?? '') + files.map(([n, , t]) => `<Override PartName="/word/${n}" ContentType="${t}"/>`).join(''),
})
const html = (body: string, more?: DocxParts) => embedded([['afchunk.html', body, 'text/html']], more)
const bytes = async (b: Blob) => new Uint8Array(await b.arrayBuffer())

const openDoc = async (body: string, parts: DocxParts) => {
  const x = await openBlob(await bareDocx(body, parts))
  const zip = async () => ZipArchive.open(new BlobSource((await x.client.call('save')) as Blob))
  const lines = () => docxToText(x.st.blocks).replace(/\t/g, ' ').trimEnd().split('\n').filter(Boolean)
  return { ...x, zip, lines }
}

describe('a page of HTML in place of the text', () => {
  test('its headings, looks, lists, table and picture are the document', async () => {
    const x = await openDoc(chunk(), html(page(`<h1>Report</h1><p>Total: <b>42</b></p><ul><li>one<ul><li>deep</li></ul></li><li>two</li></ul><table border="1"><tr><td>a</td><td>b</td></tr></table><p><img width="20" height="10" src="data:image/png;base64,${PNG}"></p>`)))
    expect(x.lines()).toEqual(['Report', 'Total: 42', '• one', '◦ deep', '• two', 'a b'])
    expect((x.st.blocks[1] as Paragraph).runs.map((r) => r.t === 'text' && [r.text, !!r.s.b])).toEqual([['Total: ', false], ['42', true]])
    expect((x.st.blocks[5] as Table).rows[0].cells.length).toBe(2)
    expect((x.st.blocks[6] as Paragraph).runs[0].t).toBe('img')
    const zip = await x.zip()
    const xml = await zip.text('word/document.xml')
    expect(xml).not.toContain('altChunk')
    expect(problems(/<w:body>([\s\S]*)<\/w:body>/.exec(xml)![1])).toEqual([])
    expect(zip.has('word/afchunk.html')).toBe(false)
    expect(zip.list().filter((e) => e.name.startsWith('word/media/')).length).toBe(1)
    expect(await zip.text('word/_rels/document.xml.rels')).not.toContain('aFChunk')
  })

  test('opening it is no change; typed into, saved and opened again it says the same', async () => {
    const x = await openDoc(chunk() + para(''), html(page('<p>Dear Ann,</p><p>all is well.</p>')))
    expect(await x.client.call('dirty')).toBe(false)
    await x.over('Ann', 'Bob')
    const again = await openBlob((await x.client.call('save')) as Blob)
    expect(docxToText(again.st.blocks).split('\n').filter(Boolean)).toEqual(['Dear Bob,', 'all is well.'])
  })

  test('it stands where the file has it, in the look the document gives such text', async () => {
    const x = await openDoc(para('Before') + chunk() + para('After'), html(page('<h1>Title</h1><p>Text</p>'), { rPrDefault: '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="28"/>', styles: '<w:style w:type="paragraph" w:styleId="Kop1"><w:name w:val="heading 1"/><w:rPr><w:color w:val="C00000"/></w:rPr></w:style>' }))
    expect(x.lines()).toEqual(['Before', 'Title', 'Text', 'After'])
    const s = (i: number) => (x.st.blocks[i] as Paragraph).runs.map((r) => r.t === 'text' && [r.s.font?.split(',')[0], r.s.sz, r.s.color])[0]
    expect(s(1)).toEqual(['"Georgia"', 14, '#c00000'])
    expect(s(2)).toEqual(['"Georgia"', 14, undefined])
    // room between the paragraphs of the page where the document gives none; else what the document gives
    const after = (y: typeof x) => (y.st.blocks[2] as Paragraph).ps.after
    expect(after(x)).toBe(8)
    expect(after(await openDoc(para('Before') + chunk(), html(page('<h1>Title</h1><p>Text</p>'), { pPrDefault: '<w:spacing w:after="60"/>' })))).toBe(3)
  })

  test('nothing in it runs or is loaded: no script, no page style, no picture of the web, no unsafe link', async () => {
    const x = await openDoc(chunk(), html(page('<script>alert(1)</script><p onclick="x()">Text <a href="javascript:x()">link</a></p><iframe src="https://a.example/"></iframe><img src="https://a.example/x.png" alt="logo"><object data="x.swf"></object>')))
    const zip = await x.zip()
    const all = (await Promise.all(zip.list().filter((e) => /\.(xml|rels)$/.test(e.name)).map((e) => zip.text(e.name)))).join('')
    expect(all).not.toMatch(/alert|javascript|onclick|a\.example/)
    expect(x.lines()[0]).toBe('Text link')
  })

  test('encodings: the one of the page, a mark at its start, XHTML', async () => {
    const latin = Uint8Array.from('<html><head><meta charset="iso-8859-1"></head><body><p>caf\u00e9</p></body></html>', (c) => c.charCodeAt(0))
    const utf16 = new Uint8Array([0xff, 0xfe, ...new Uint8Array(new Uint16Array([...'<html><body><p>caf\u00e9</p></body></html>'].map((c) => c.charCodeAt(0))).buffer)])
    const xhtml = '<?xml version="1.0" encoding="UTF-8"?>\n<html xmlns="http://www.w3.org/1999/xhtml"><body><p>caf\u00e9</p></body></html>'
    for (const [data, type] of [[latin, 'text/html'], [utf16, 'text/html'], [xhtml, 'application/xhtml+xml']] as const) expect((await openDoc(chunk(), embedded([['a.htm', data, type]]))).lines()).toEqual(['caf\u00e9'])
  })

  test('a page saved with its pictures (MHTML), as html-docx-js writes it, in a file with no styles', async () => {
    const mht = ['MIME-Version: 1.0', 'Content-Type: multipart/related;', '    type="text/html";', '    boundary="----=mhtDocumentPart"', '', '', '------=mhtDocumentPart', 'Content-Type: text/html;', '    charset="utf-8"', 'Content-Transfer-Encoding: quoted-printable', 'Content-Location: file:///C:/fake/document.html', '', '<h1>Caf=C3=A9</h1><p><img src=3D"file:///C:/fake/image0.png" width=3D"30" height=3D"30"></p>', '', '------=mhtDocumentPart', 'Content-Type: image/png', 'Content-Transfer-Encoding: base64', 'Content-Location: file:///C:/fake/image0.png', '', PNG, '', '------=mhtDocumentPart--'].join('\n')
    const x = await openDoc(chunk(), embedded([['afchunk.mht', mht, 'message/rfc822']]))
    expect(x.lines()).toEqual(['Café'])
    expect((x.st.blocks[1] as Paragraph).runs[0].t).toBe('img')
  })
})

describe('other files', () => {
  test('RTF and text', async () => {
    const x = await openDoc(chunk('rId5') + para('between') + chunk('rId6'), embedded([['a.rtf', '{\\rtf1\\ansi Hello {\\b big} world\\par}', 'application/rtf'], ['b.txt', 'one\r\ntwo', 'text/plain']]))
    expect(x.lines()).toEqual(['Hello big world', 'between', 'one', 'two'])
  })

  test('a Word document: its lists, styles, notes, links and pictures come with it, under names of their own', async () => {
    const link = `<w:hyperlink r:id="rIdA"><w:r><w:t>site</w:t></w:r></w:hyperlink>`
    const pic = `<w:r><w:drawing><wp:inline><wp:extent cx="190500" cy="190500"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="P"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdP"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
    const lists = listParts('<w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1)"/>')
    const inner = await bareDocx(
      item('first') + item('second') + para('Loud', '<w:pStyle w:val="Loud"/>') + `<w:p>${link}${pic}<w:r><w:footnoteReference w:id="1"/></w:r></w:p>` + `<w:p><w:pPr><w:sectPr><w:pgSz w:w="5000" w:h="5000"/></w:sectPr></w:pPr></w:p>`,
      {
        styles: '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Loud"><w:name w:val="Loud"/><w:basedOn w:val="Base"/><w:rPr><w:b/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Base"><w:name w:val="Base"/><w:rPr><w:color w:val="00AA00"/></w:rPr></w:style>',
        files: { ...lists.files, 'word/media/image1.png': new Uint8Array(Buffer.from(PNG, 'base64')), 'word/footnotes.xml': wordPart('footnotes', '<w:footnote w:id="1"><w:p><w:r><w:t>the note</w:t></w:r></w:p></w:footnote>') },
        rels: `${lists.rels}<Relationship Id="rIdA" Type="${REL}/hyperlink" Target="https://a.example/" TargetMode="External"/><Relationship Id="rIdP" Type="${REL}/image" Target="media/image1.png"/><Relationship Id="rIdF" Type="${REL}/footnotes" Target="footnotes.xml"/>`,
        types: `${lists.types}<Default Extension="png" ContentType="image/png"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>`,
      },
    )
    const own = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>')
    // (a style of that id that is another one, a list of that number)
    const x = await openDoc(item('own') + chunk() + item('own too') + chunk(), embedded([['in.docx', await bytes(inner), DOCX]], { ...own, styles: '<w:style w:type="paragraph" w:styleId="Loud"><w:name w:val="Quiet"/><w:rPr><w:sz w:val="12"/></w:rPr></w:style>' }))
    const twice = ['a) first', 'b) second', 'Loud']
    expect(x.lines().filter((l) => !l.startsWith('site'))).toEqual(['1. own', ...twice, '2. own too', ...twice])
    const loud = (x.st.blocks[3] as Paragraph).runs[0]
    expect(loud.t === 'text' && [loud.s.b, loud.s.color, loud.s.sz]).toEqual([true, '#00aa00', 11])
    const kinds = (x.st.blocks[4] as Paragraph).runs.map((r) => r.t)
    expect(kinds.slice(0, 2)).toEqual(['text', 'img'])
    const zip = await x.zip()
    const xml = await zip.text('word/document.xml')
    expect(problems(/<w:body>([\s\S]*)<\/w:body>/.exec(xml)![1])).toEqual([])
    // the pages stay those of the document
    expect(xml.match(/<w:sectPr/g)!.length).toBe(1)
    const notes = await zip.text('word/footnotes.xml')
    expect(notes.match(/the note/g)!.length).toBe(2)
    expect([...xml.matchAll(/<w:footnoteReference w:id="(\d+)"/g)].map((m) => m[1])).toEqual([...notes.matchAll(/<w:footnote w:id="(\d+)"><w:p><w:r><w:t>the/g)].map((m) => m[1]))
    // one picture, one link, used twice
    expect(zip.list().filter((e) => e.name.startsWith('word/media/')).length).toBe(1)
    const rels = await zip.text('word/_rels/document.xml.rels')
    for (const [, id] of xml.matchAll(/r:(?:id|embed)="([^"]+)"/g)) expect(rels).toContain(`Id="${id}"`)
  })
})

describe('a Word document in one that says nothing of its looks', () => {
  /** without the styles `bareDocx` writes */
  const noStyles = async (blob: Blob) => {
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
    const { path } = await pkg.mainPart()
    const rel = [...(await pkg.rels(path)).values()].find((r) => r.type.endsWith('/styles'))
    if (rel) await pkg.dropOrphaned(() => pkg.removeRels(path, [rel.id]))
    expect(pkg.has('word/styles.xml')).toBe(false)
    return pkg.save(DOCX)
  }
  const openIn = async (body: string, inner: Blob, more?: DocxParts) => {
    const x = await openBlob(await noStyles(await bareDocx(body, embedded([['in.docx', await bytes(inner), DOCX]], more))))
    return { ...x, lines: docxToText(x.st.blocks).replace(/\t/g, ' ').trimEnd().split('\n').filter(Boolean), zip: await ZipArchive.open(new BlobSource((await x.client.call('save')) as Blob)) }
  }
  const lists = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>')
  const STYLE = '<w:style w:type="paragraph" w:styleId="ListNumber"><w:name w:val="List Number"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>'
  const inList = (s: string) => para(s, '<w:pStyle w:val="ListNumber"/>')

  test('the list its style is in comes with the style; what names that list itself goes on in it', async () => {
    const inner = await bareDocx(inList('first') + inList('second') + item('third'), { ...lists, styles: STYLE })
    const x = await openIn(chunk(), inner)
    expect(x.lines).toEqual(['1. first', '2. second', '3. third'])
    const id = /<w:numId w:val="(\d+)"/.exec(await x.zip.text('word/styles.xml'))![1]
    expect(await x.zip.text('word/numbering.xml')).toContain(`<w:num w:numId="${id}"`)
    // (a list of that number the document has is another one)
    const y = await openIn(chunk(), inner, listParts('<w:numFmt w:val="upperRoman"/><w:lvlText w:val="%1)"/>'))
    expect(y.lines).toEqual(['1. first', '2. second', '3. third'])
    // (text beside it: the style is put with the document's, as one of its own)
    expect((await openIn(para('text') + chunk(), inner)).lines).toEqual(['text', '1. first', '2. second', '3. third'])
  })

  test('its fonts are those of its theme', async () => {
    const theme = `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T"><a:themeElements><a:clrScheme name="T">${['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map((n) => `<a:${n}><a:srgbClr val="000000"/></a:${n}>`).join('')}</a:clrScheme><a:fontScheme name="T"><a:majorFont><a:latin typeface="Georgia"/></a:majorFont><a:minorFont><a:latin typeface="Verdana"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>`
    const inner = await bareDocx(para('Text', '<w:pStyle w:val="Own"/>'), {
      styles: '<w:style w:type="paragraph" w:styleId="Own"><w:name w:val="Own"/><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/></w:rPr></w:style>',
      files: { 'word/theme/theme1.xml': theme },
      rels: `<Relationship Id="rIdT" Type="${REL}/theme" Target="theme/theme1.xml"/>`,
      types: '<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    })
    const run = ((await openIn(chunk(), inner)).st.blocks[0] as Paragraph).runs[0]
    expect(run.t === 'text' && run.s.font).toContain('Verdana')
  })
})

test('tracked changes get numbers of their own, the two ends of a move the same', async () => {
  const ins = (s: string) => `<w:p><w:ins w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>${s}</w:t></w:r></w:ins></w:p>`
  const move = '<w:p><w:moveToRangeStart w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z" w:name="m"/><w:moveTo w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>moved</w:t></w:r></w:moveTo><w:moveToRangeEnd w:id="2"/></w:p>'
  const x = await openDoc(ins('own') + chunk() + chunk(), embedded([['in.docx', await bytes(await bareDocx(ins('in') + move)), DOCX]]))
  const xml = await (await x.zip()).text('word/document.xml')
  const ids = [...xml.matchAll(/<w:(ins|moveTo|moveToRangeStart) [^>]*?w:id="(\d+)"/g)].map((m) => m[2])
  expect([ids.length, new Set(ids).size]).toEqual([7, 7])
  expect([...xml.matchAll(/<w:moveToRangeEnd w:id="(\d+)"/g)].map((m) => m[1])).toEqual([...xml.matchAll(/<w:moveToRangeStart w:id="(\d+)"/g)].map((m) => m[1]))
})

describe('the work grows as the file does', () => {
  /** how much text of the packages' parts is read and written when a document is opened */
  const work = async (blob: Blob) => {
    const { text, setPart } = OpcPackage.prototype
    let n = 0
    OpcPackage.prototype.text = async function (path) {
      const s = await text.call(this, path)
      n += s.length
      return s
    }
    OpcPackage.prototype.setPart = function (path, data) {
      n += typeof data === 'string' ? data.length : 0
      setPart.call(this, path, data)
    }
    try {
      const x = await openBlob(blob)
      return { n, blocks: x.st.blocks }
    } finally {
      Object.assign(OpcPackage.prototype, { text, setPart })
    }
  }
  const range = (n: number) => Array.from({ length: n }, (_, i) => i + 1)

  test('many links of a page', async () => {
    const at = async (n: number) => work(await bareDocx(chunk(), html(page(range(n).map((i) => `<p><a href="https://a.example/${i}">link ${i}</a></p>`).join('')))))
    const [few, many] = [await at(100), await at(800)]
    const last = (many.blocks[799] as Paragraph).runs[0]
    expect(last.t === 'text' && last.href).toBe('https://a.example/800')
    expect(many.n / few.n).toBeLessThan(10)
  })

  test('many footnotes, each with a link', async () => {
    const at = async (n: number) => {
      const inner = await bareDocx(range(n).map((i) => `<w:p><w:r><w:t>t</w:t></w:r><w:r><w:footnoteReference w:id="${i}"/></w:r></w:p>`).join(''), {
        files: {
          'word/footnotes.xml': wordPart('footnotes', range(n).map((i) => `<w:footnote w:id="${i}"><w:p><w:hyperlink r:id="rL${i}"><w:r><w:t>note ${i}</w:t></w:r></w:hyperlink></w:p></w:footnote>`).join('')),
          'word/_rels/footnotes.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${range(n).map((i) => `<Relationship Id="rL${i}" Type="${REL}/hyperlink" Target="https://a.example/${i}" TargetMode="External"/>`).join('')}</Relationships>`,
        },
        rels: `<Relationship Id="rIdF" Type="${REL}/footnotes" Target="footnotes.xml"/>`,
        types: '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
      })
      return work(await bareDocx(chunk(), embedded([['in.docx', await bytes(inner), DOCX]])))
    }
    const [few, many] = [await at(50), await at(400)]
    expect(many.blocks.length).toBe(400)
    expect(many.n / few.n).toBeLessThan(10)
  })
})

describe('where one may stand', () => {
  test('a cell, a content control; two tables that meet stay two', async () => {
    const cell = table([['x', 'y']]).replace(/<w:p><w:r><w:t[^>]*>y<\/w:t><\/w:r><\/w:p>/, chunk())
    const x = await openDoc(`${cell}<w:sdt><w:sdtContent>${chunk()}</w:sdtContent></w:sdt>${table([['z']])}`, html(page('<p>in</p><table border="1"><tr><td>t</td></tr></table>')))
    const xml = await (await x.zip()).text('word/document.xml')
    expect(problems(/<w:body>([\s\S]*)<\/w:body>/.exec(xml)![1])).toEqual([])
    // (a cell ends with a paragraph)
    expect(xml).toMatch(/<\/w:tbl><w:p\/><\/w:tc>/)
    expect(xml).toMatch(/<\/w:tbl><w:p\/><\/w:sdtContent>/)
    const y = await openDoc(table([['z']]) + chunk() + table([['z']]), html(page('<table border="1"><tr><td>t</td></tr></table>')))
    expect(y.st.blocks.map((b) => b.t)).toEqual(['tbl', 'p', 'tbl', 'p', 'tbl'])
  })

  test('a header', async () => {
    const x = await openDoc(para('body'), {
      sectPr: '<w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/>',
      files: { 'word/header1.xml': wordPart('hdr', chunk('rId1')), 'word/h.html': page('<p>of the head</p>'), 'word/_rels/header1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/aFChunk" Target="h.html"/></Relationships>` },
      rels: `<Relationship Id="rIdH" Type="${REL}/header" Target="header1.xml"/>`,
      types: '<Default Extension="html" ContentType="text/html"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
    })
    expect(await (await x.zip()).text('word/header1.xml')).toMatch(/<w:hdr[^>]*><w:p>.*of the head.*<\/w:p><\/w:hdr>/)
  })
})

describe('one that cannot be read', () => {
  const told = async (body: string, parts: DocxParts) => {
    const { DocumentClient } = await import('../src/core/worker/client')
    const client = await DocumentClient.open(await bareDocx(body, parts), { worker: false })
    clients.push(client)
    const out: string[] = []
    client.on('warning', (w: { text: string }) => out.push(w.text))
    await client.call('docx.start')
    return { out, xml: await (await ZipArchive.open(new BlobSource((await client.call('save')) as Blob))).text('word/document.xml') }
  }

  test('of another type, missing, outside the file, broken: said, and kept in the file', async () => {
    const cases: [DocxParts, RegExp][] = [
      [embedded([['a.bin', new Uint8Array([1, 2, 3]), 'application/octet-stream']]), /a\.bin: of a type that is not known/],
      [embedded([['a.docx', new Uint8Array([0x50, 0x4b, 3, 4, 9, 9]), DOCX]]), /a\.docx\)/],
      [{ rels: `<Relationship Id="rId5" Type="${REL}/aFChunk" Target="gone.html"/>` }, /gone\.html: missing/],
      [{ rels: `<Relationship Id="rId5" Type="${REL}/aFChunk" Target="https://a.example/x.html" TargetMode="External"/>` }, /x\.html: outside the file/],
    ]
    for (const [parts, says] of cases) {
      const { out, xml } = await told(para('text') + chunk(), parts)
      expect(out.length).toBe(1)
      expect(out[0]).toMatch(says)
      expect(xml).toContain('<w:altChunk r:id="rId5"/>')
    }
    expect((await told(para('text'), html(page('x')))).out).toEqual([])
  })

  test('their size has a limit, also when one is named many times', async () => {
    const had = CHUNK_LIMITS.bytes
    CHUNK_LIMITS.bytes = 1 << 20
    try {
      const big = await told(chunk(), html(page(`<p>${'x'.repeat(1 << 20)}</p>`)))
      expect(big.out[0]).toContain('afchunk.html: too large')
      const many = await told(chunk().repeat(500), html(page('<p>y</p>')))
      expect(many.out[0]).toContain('afchunk.html: too large')
      expect(many.xml.match(/<w:t[ >][^<]*y/g)!.length).toBeLessThan(65)
      expect(many.xml).toContain('altChunk')
    } finally {
      CHUNK_LIMITS.bytes = had
    }
  })

  test('a document that says it is smaller than it is', async () => {
    const inner = await bytes(await bareDocx(para('y'.repeat(200_000))))
    const view = new DataView(inner.buffer)
    for (let i = 0; i < inner.length - 46; i++) if (view.getUint32(i, true) === 0x02014b50) view.setUint32(i + 24, Math.min(view.getUint32(i + 24, true), 4000), true)
    expect((await told(chunk(), embedded([['a.docx', inner, DOCX]]))).out[0]).toContain('a.docx: too large')
  })

  test('a document in itself ends', async () => {
    const inner = await bareDocx(para('inner') + chunk(), html(page('deep')))
    const { out, xml } = await told(chunk(), embedded([['a.docx', await bytes(inner), DOCX]]))
    expect(xml).toContain('inner')
    expect(out[0]).toContain('embedded in an embedded document')
  })
})

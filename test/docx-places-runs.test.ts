/** A comment on a run of no text (a field, a shape, a content control of a picture) is found in a header, a note and a text box too */
import { afterEach, expect, test } from 'bun:test'
import { headerFooters, noteStories, type Notes } from '../src/react/docx/walk'
import { noted } from './docx-places-builder'
import { bareDocx, para, wordPart } from './docx-builder'
import { closeAll, open } from './odt-check'

afterEach(closeAll)

const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
const p = (...x: string[]) => `<w:p>${x.join('')}</w:p>`
const field = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>'
const rect = '<w:r><w:pict><v:rect style="width:20pt;height:20pt"/></w:pict></w:r>'
const control = `<w:sdt><w:sdtContent>${rect}</w:sdtContent></w:sdt>`
const box = (inner: string) => `<w:r><w:pict><v:shape style="width:200pt;height:40pt"><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`

test('comments on a field, a shape and a control in a header, a footnote and a text box have places', async () => {
  const where = ['field in the header', 'shape in the footnote', 'control in a text box', 'shape in a box of the header']
  const comments = where.map((w, i) => `<w:comment w:id="${i}" w:author="Ann"><w:p><w:r><w:t>${w}</w:t></w:r></w:p></w:comment>`).join('')
  const rel = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${REL}${type}" Target="${target}"/>`
  const part = (name: string, type: string) => `<Override PartName="/word/${name}.xml" ContentType="${CT}${type}+xml"/>`
  const body = p(`<w:r><w:footnoteReference w:id="1"/></w:r>`, box(p(noted(2, control)))) + para('end')
  const src = await bareDocx(body, {
      sectPr: '<w:headerReference w:type="default" r:id="rIdH"/>',
      files: {
        'word/header1.xml': wordPart('hdr', p(noted(0, field), box(p(noted(3, rect))))),
        'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="1">${p(noted(1, rect))}</w:footnote>`),
        'word/comments.xml': wordPart('comments', comments),
      },
      rels: rel('rIdH', 'header', 'header1.xml') + rel('rIdFn', 'footnotes', 'footnotes.xml') + rel('rIdC', 'comments', 'comments.xml'),
      types: part('header1', 'header') + part('footnotes', 'footnotes') + part('comments', 'comments'),
  })
  // as opened, and as saved and opened again
  const first = await open(src, {}, 'a.docx')
  for (const file of [src, await first.client.call('save')]) {
    const doc = await open(file, {}, 'a.docx')
    const again = await open(file, {}, 'a.docx')
    let meta: Parameters<typeof headerFooters>[1] = null
    again.client.on('docx:meta', (m) => (meta = { ...meta!, ...m }))
    await again.client.call('docx.start')
    const others = [...headerFooters(doc.st.blocks, meta), ...noteStories((await doc.client.call('docx.notes')) as Notes)]
    const found = doc.ed.commentPlaces(others)
    const list = await doc.client.call('comments.list')
    expect([...found].map(([id, at]) => `${list.find((c) => c.id === id)!.text}: ${at.where}`).sort()).toEqual(
      ['control in a text box: textbox', 'field in the header: header', 'shape in a box of the header: header', 'shape in the footnote: footnote'],
    )
  }
})

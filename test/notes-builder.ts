/** Workbooks with notes as Excel writes them (`comments1.xml` and the VML of their boxes), for tests */
import { book, rows, type CellSpec } from './xlsx-builder'
import { parseRef } from '../src/core/xlsx/workbook'

export interface NoteSpec {
  ref: string
  /** XML text, with the author's name where the note has it */
  text: string
  author?: string
  /** the VML that says whether it stays visible */
  visible?: string
  anchor?: string
  fill?: string
}

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

export function notesBook(notes: NoteSpec[], o: { rows?: CellSpec[][]; tail?: string; styles?: string; head?: string } = {}): Promise<Blob> {
  const authors = [...new Set(notes.map((n) => n.author ?? ''))]
  const shape = (n: NoteSpec, i: number) => {
    const [r, c] = parseRef(n.ref)
    return (
      `<v:shape id="_x0000_s${1025 + i}" type="#_x0000_t202" style='position:absolute;margin-left:59pt;margin-top:1pt;width:108pt;height:59pt;z-index:${i + 1};visibility:${n.visible ? 'visible' : 'hidden'}' fillcolor="${n.fill ?? '#ffffe1'}" o:insetmode="auto">` +
      `<v:textbox/><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>\n${n.anchor ?? `${c + 1}, 15, ${r}, 2, ${c + 3}, 15, ${r + 4}, 16`}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${r}</x:Row><x:Column>${c}</x:Column>${n.visible ?? ''}</x:ClientData></v:shape>`
    )
  }
  return book({
    styles: o.styles,
    sheets: [{ name: 'S', rows: rows(o.rows ?? [['a', 'b', 'c']]), head: o.head, tail: `${o.tail ?? ''}<legacyDrawing r:id="rId1"/>` }, { name: 'T', rows: '' }],
    types: '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/><Relationship Id="rId2" Type="${R}/comments" Target="../comments1.xml"/></Relationships>`,
      'xl/comments1.xml': `<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors>${authors.map((a) => `<author>${a}</author>`).join('')}</authors><commentList>${notes.map((n) => `<comment ref="${n.ref}" authorId="${authors.indexOf(n.author ?? '')}"><text><r><t xml:space="preserve">${n.text}</t></r></text></comment>`).join('')}</commentList></comments>`,
      'xl/drawings/vmlDrawing1.vml': `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"/>${notes.map(shape).join('')}</xml>`,
    },
  })
}

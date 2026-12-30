/** A Word document with text in every place a document has one, and a comment in each (in its own module: the browser tests build it too) */
import { bareDocx, listParts, para, wordPart } from './docx-builder'

const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
const t = (x: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${x}</w:t></w:r>`
const p = (...x: string[]) => `<w:p>${x.join('')}</w:p>`
/** `x` covered by comment `id` */
export const noted = (id: number, x: string) => `<w:commentRangeStart w:id="${id}"/>${x}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`
const box = (inner: string) => `<w:r><w:pict><v:shape style="width:200pt;height:40pt"><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
const tbl = (...rows: string[]) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>${rows.join('')}</w:tbl>`
const tr = (cells: string[], trPr = '') => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${c}</w:tc>`).join('')}</w:tr>`

/** the comments, by w:id: where each is */
export const COMMENTED = ['body', 'nested table', 'header', 'footnote', 'text box']

export function placesDocx(extra = ''): Promise<Blob> {
  const num = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="(%1)"/>')
  const numbered = (x: string) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${x}</w:p>`
  const link = `<w:hyperlink r:id="rIdLink">${t('LINKWORD', '<w:color w:val="0563C1"/><w:u w:val="single"/>')}</w:hyperlink>`
  const nested = tbl(tr([p(noted(1, t('NESTEDWORD'))), para('N2')]))
  const body =
    p(noted(0, t('BODYWORD')), t(' starts the body. ')) +
    p(t('A clause with a note'), `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>`, t(' and an endnote'), `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="1"/></w:r>`, t('.')) +
    p(t('Holds a box '), box(p(noted(4, t('TEXTBOXWORD'))) + tbl(tr([para('BOXCELL'), para('b2')])))) +
    tbl(
      tr([para('OUTERCELL') + nested + para(''), numbered(t('first item')) + numbered(t('second ')) + p(link, t(' and '), t('BOLDWORD', '<w:b/>'))]),
      tr([para('GONEROW'), para('gone too')], '<w:del w:id="90" w:author="A"/>').replace(/<w:t xml:space="preserve">(GONEROW|gone too)<\/w:t>/g, '<w:delText>$1</w:delText>').replace(/<w:r><w:delText>(.*?)<\/w:delText><\/w:r>/g, '<w:del w:id="91" w:author="A"><w:r><w:delText>$1</w:delText></w:r></w:del>'),
      tr([para('LASTCELL'), para('x')]),
    ) +
    p(t('Page '), `<w:fldSimple w:instr=" PAGE "><w:r><w:t>3</w:t></w:r></w:fldSimple>`, t(' of '), '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> NUMPAGES </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>') +
    extra +
    para('Body end.')
  const note = (kind: string, inner: string) =>
    wordPart(`${kind}s`, `<w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}><w:${kind} w:id="1"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Ref/></w:r>${inner}</w:p></w:${kind}>`)
  const comments = COMMENTED.map((where, i) => `<w:comment w:id="${i}" w:author="Ann" w:date="2026-11-01T10:0${i}:00Z" w:initials="A"><w:p><w:r><w:t>On the ${where}</w:t></w:r></w:p></w:comment>`).join('')
  const rel = (id: string, type: string, target: string, more = '') => `<Relationship Id="${id}" Type="${REL}${type}" Target="${target}"${more}/>`
  const part = (name: string, type: string) => `<Override PartName="/word/${name}.xml" ContentType="${CT}${type}+xml"/>`
  return bareDocx(body, {
    sectPr: '<w:headerReference w:type="default" r:id="rIdH"/><w:footerReference w:type="default" r:id="rIdF"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>',
    files: {
      ...num.files,
      'word/header1.xml': wordPart('hdr', p(noted(2, t('HEADERWORD')), t(' top '), box(para('HEADERBOXWORD')))),
      'word/footer1.xml': wordPart('ftr', para('FOOTERWORD bottom')),
      'word/footnotes.xml': note('footnote', t(' The ') + noted(3, t('FOOTNOTEWORD')) + t(' text.')),
      'word/endnotes.xml': note('endnote', t(' The ENDNOTEWORD text.')),
      'word/comments.xml': wordPart('comments', comments),
    },
    rels:
      num.rels +
      rel('rIdH', 'header', 'header1.xml') +
      rel('rIdF', 'footer', 'footer1.xml') +
      rel('rIdFn', 'footnotes', 'footnotes.xml') +
      rel('rIdEn', 'endnotes', 'endnotes.xml') +
      rel('rIdC', 'comments', 'comments.xml') +
      rel('rIdLink', 'hyperlink', 'https://example.com/a', ' TargetMode="External"'),
    types: num.types + part('header1', 'header') + part('footer1', 'footer') + part('footnotes', 'footnotes') + part('endnotes', 'endnotes') + part('comments', 'comments'),
  })
}

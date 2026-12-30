/** The DOCX package of a read RTF document: document, styles, numbering, settings, headers / footers, notes, media. */
import { addDocProps } from '../props'
import { OoxmlPack, WML_CT as WML, WML_NS as NS, wmlDocumentXml, wmlNotesXml, XML_HEAD } from '../../ooxml'
import { rPrSet } from './props'
import { COMMENTS_EX_REL, commentsXml, noteProps, settingsXml, withBackground } from '../word'
import type { DocSetup } from './model'
import type { RtfReader } from './reader'

const LEVELS = ['trackedChanges', 'comments', 'forms', 'readOnly'] as const

/** `\protlevel` counts where the protection is on; else the older words say what is protected */
function protection(d: DocSetup) {
  const edit = (d.enforced ? LEVELS[d.protectLevel ?? -1] : undefined) ?? d.protect
  return edit && { edit, enforced: d.enforced !== false }
}

const REFERENCE = /<w:commentReference w:id="(\d+)"\/>/g
const MARK = /<w:commentRange(Start|End) w:atn="(-?\d+)"\/>|<w:commentReference w:id="(\d+)"\/>/g

/**
 * A part with its comments numbered. A range stays where the part has its comment's reference, from the first start to
 * the first end after it (a file may say either twice).
 */
function commented(xml: string, refs: Map<string, number>, ids: Map<number, number>): string {
  const marks = [...xml.matchAll(MARK)]
  if (!marks.length) return xml
  const here = new Set(marks.filter((m) => m[3] !== undefined).map((m) => Number(m[3])))
  const from = new Map<string, number>()
  const to = new Map<string, number>()
  for (const m of marks) {
    if (m[1] === 'Start' && !from.has(m[2])) from.set(m[2], m.index)
    else if (m[1] === 'End' && from.has(m[2]) && !to.has(m[2])) to.set(m[2], m.index)
  }
  return xml.replace(MARK, (_, end: string | undefined, ref: string, k: string | undefined, at: number) => {
    if (k !== undefined) return `<w:commentReference w:id="${ids.get(Number(k))}"/>`
    const n = refs.get(ref)
    const kept = n !== undefined && here.has(n) && to.has(ref) && (end === 'Start' ? from : to).get(ref) === at
    return kept ? `<w:commentRange${end} w:id="${ids.get(n)}"/>` : ''
  })
}

export function packDocx(r: RtfReader, wrap?: { before: string; after: string }): Promise<Blob> {
  const pack = new OoxmlPack('word/document.xml', `${WML}.document`)
  const doc = r.docPart
  const add = (path: string, type: string, xml: string, part?: typeof doc) => pack.add(path, xml, `${WML}.${type}+xml`, part)

  // styles: the document defaults, then the stylesheet's styles
  const st = r.styles
  const background = (xml: string) => (r.doc.background ? withBackground(xml, r.doc.background) : xml)
  const dRPr = rPrSet(r.tables, st.defChp)
  // (an RTF paragraph has widow control only with \widowctrl (the document) or \widctlpar; OOXML without it means on)
  const dPPr = st.defPap.widctl ? '' : '<w:widowControl w:val="0"/>'
  add(
    'word/styles.xml',
    'styles',
    `${XML_HEAD}<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr>${dRPr}</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>${dPPr}</w:pPr></w:pPrDefault></w:docDefaults>${st.xml((ls) => r.num.numId(ls))}</w:styles>`,
  )
  doc.rel('styles', 'styles.xml')

  const numbering = r.num.xml()
  if (numbering) {
    add('word/numbering.xml', 'numbering', `${XML_HEAD}<w:numbering ${NS}>${numbering}</w:numbering>`)
    doc.rel('numbering', 'numbering.xml')
  }

  const d = r.doc
  const notes = r.footnotes.length > 0
  const ends = r.endnotes.length > 0
  add(
    'word/settings.xml',
    'settings',
    settingsXml(NS, {
      background: !!d.background,
      mirrorMargins: d.mirror,
      trackRevisions: d.trackRevisions,
      protection: protection(d),
      autoHyphenation: d.hyphenate,
      defaultTab: d.deftab,
      evenAndOddHeaders: d.facing,
      addSpace: !d.htmlSpace,
      notePr:
        noteProps('footnotePr', { ...d.ftn, ...r.sect.ftn }, 'decimal', notes ? '<w:footnote w:id="-1"/><w:footnote w:id="0"/>' : '') +
        noteProps('endnotePr', { ...d.aftn, ...r.sect.aftn }, 'lowerRoman', ends ? '<w:endnote w:id="-1"/><w:endnote w:id="0"/>' : ''),
    }),
  )
  doc.rel('settings', 'settings.xml')

  // the comments that are referred to: one of a header or a text box (Word has none there), or one whose place the
  // conversion left out, is none. They are numbered in the order they keep
  const places = [r.body.blocks, r.footnotes, r.endnotes].flat()
  const placed = new Set<number>()
  for (const x of places) for (const m of x.matchAll(REFERENCE)) placed.add(Number(m[1]))
  const ids = new Map([...placed].sort((a, b) => a - b).map((k, id) => [k, id]))
  // (the nearest comment up its thread that is kept: parents come before their replies)
  const up: (number | undefined)[] = []
  r.comments.forEach(({ parent: p }, k) => (up[k] = p === undefined ? undefined : ids.has(p) ? p : up[p]))
  const comments = [...ids.keys()].map((k) => ({ ...r.comments[k], parent: ids.get(up[k] ?? -1) }))
  const marked = (xml: string) => commented(xml, r.atnRefs, ids)

  if (notes) {
    add('word/footnotes.xml', 'footnotes', wmlNotesXml('footnote', marked(r.footnotes.join(''))), r.notePart)
    doc.rel('footnotes', 'footnotes.xml')
  }
  if (ends) {
    add('word/endnotes.xml', 'endnotes', wmlNotesXml('endnote', marked(r.endnotes.join(''))), r.endPart)
    doc.rel('endnotes', 'endnotes.xml')
  }

  for (const [path, { part, xml }] of r.hfFiles) {
    const header = /\/header\d+\.xml$/.test(path)
    const tag = header ? 'hdr' : 'ftr'
    add(path, header ? 'header' : 'footer', `${XML_HEAD}<w:${tag} ${NS}>${marked(xml)}</w:${tag}>`, part)
  }

  if (comments.length) {
    const made = commentsXml(NS, comments)
    add('word/comments.xml', 'comments', made.comments, r.atnPart)
    doc.rel('comments', 'comments.xml')
    if (made.extended) {
      add('word/commentsExtended.xml', 'commentsExtended', made.extended)
      doc.rel(COMMENTS_EX_REL, 'commentsExtended.xml')
    }
  }

  for (const [path, bytes] of r.media.files) pack.addMedia(path, bytes)
  const body = (wrap?.before ?? '') + (r.body.blocks.join('') || '<w:p/>') + (wrap?.after ?? '')
  pack.addMain(doc, background(wmlDocumentXml(marked(body), r.finalSect)))
  addDocProps(pack, r.props)
  // (no clock in the package either: every conversion of a file gives the same bytes)
  return pack.pack({ undated: true })
}

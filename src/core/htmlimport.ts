/**
 * The paragraphs the HTML reader finds (`htmlToParas`) as the paragraphs a document is built from: the one mapping of
 * them, for HTML and Markdown files and mail bodies; each caller says what it can keep (`Keep`).
 */
import { awayWords, cleanAlt } from './docx/away'
import type { ImportPara, ImportPicture, ImportRun } from './convert'
import type { PastedPara } from './html'
import { base64 } from './mail/mime'
import { pictureExt, pictureSize } from './mail/picture'

/** the bytes of a picture, and what they say of it */
export interface PictureBytes {
  data: Uint8Array
  ext: string
  /** its size in px, when it can be read */
  own: { w: number; h: number } | null
}

/** bytes read as a picture; null: none a document is given */
export function readPicture(data: Uint8Array): PictureBytes | null {
  const ext = pictureExt(data)
  return ext ? { data, ext, own: pictureSize(data) } : null
}

/** a picture of a data: URL, at the size the HTML gives or its own */
export function dataPicture(url: string, wPt: number, hPt: number, alt?: string): ImportPicture | null {
  const m = /^data:[^,]*?;base64,(.*)$/is.exec(url)
  const picture = m && readPicture(base64(m[1]))
  return picture && sizedPicture(picture, wPt, hPt, alt)
}

/** a picture at the size the HTML gives, else its own; null when neither says one */
export function sizedPicture({ data, ext, own }: PictureBytes, wPt: number, hPt: number, alt?: string): ImportPicture | null {
  let w = wPt * (4 / 3)
  let h = hPt * (4 / 3)
  if (own) {
    if (!w && !h) ({ w, h } = own)
    else if (!w) w = (h * own.w) / own.h
    else if (!h) h = (w * own.h) / own.w
  }
  if (!(w > 0 && h > 0)) return null
  return { data, ext, w, h, ...(alt ? { alt } : {}) }
}

/**
 * What the caller can keep, beyond headings, lists with their start numbers, and text with its look and links. Tables
 * and pictures are kept when the reader was asked for them (`htmlToParas`).
 */
export interface Keep {
  /** how deep a list item is nested: else every list is flat (a file that is saved again writes no levels) */
  levels?: boolean
  /** the picture of an address, where more than data: URLs are known (`Read.picture`); null: it cannot be drawn */
  picture?: typeof dataPicture
}

/** an indent in a file in the steps a document is indented by here, half an inch */
export const indentSteps = (place: PastedPara['place']) => (place ? Math.min(12, Math.round(place.indent / 36)) : 0)

export function importParas(paras: PastedPara[], keep: Keep = {}): ImportPara[] {
  return paras.map((p): ImportPara => {
    if (p.atom) return p.atom
    if (p.table) {
      return {
        runs: [],
        table: {
          rows: p.table.map((r) => r.map((c) => ({ paras: importParas(c.paras, keep), colSpan: c.colSpan, rowSpan: c.rowSpan, ...(c.fill ? { fill: c.fill } : {}) }))),
          borders: !!p.border,
        },
      }
    }
    const runs = p.runs.flatMap((r): ImportRun[] => {
      if (r.t === 'text') return [{ text: r.text, set: r.d, href: r.href }]
      // (into a new document: a picture that is not in one is its words)
      if (r.t === 'img' && r.away !== undefined) return [{ text: awayWords({ alt: r.alt, away: r.away }), href: r.href }]
      if (r.t === 'img') {
        const picture = (keep.picture ?? dataPicture)(r.target, r.w, r.h, r.alt)
        if (picture) return [{ text: '', picture, ...(r.href ? { href: r.href } : {}) }]
        // (bytes that are no picture this can draw: what a picture that is not loaded is, its words)
        const alt = cleanAlt(r.alt ?? '').trim()
        return alt ? [{ text: `[${alt}]`, href: r.href, ...(r.href ? { set: { u: 'single', color: '#0563c1' } } : {}) }] : []
      }
      if (r.t === 'ref' && r.math) return [{ text: '', math: r.math }]
      return []
    })
    return {
      runs,
      ...(p.blank && Object.keys(p.blank).length ? { mark: p.blank } : {}),
      heading: p.heading,
      list: p.list,
      ...(keep.levels && p.level ? { level: p.level } : {}),
      ...(p.start !== undefined ? { start: p.start } : {}),
      ...(p.listId ? { listId: p.listId } : {}),
      // (a file's paragraphs; an item's indent is its list's)
      ...(p.place?.align ? { align: p.place.align } : {}),
      ...(!p.list && indentSteps(p.place) ? { indent: indentSteps(p.place) } : {}),
    }
  })
}

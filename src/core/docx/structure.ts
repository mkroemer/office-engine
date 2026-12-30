/**
 * What a block of a document IS, asked by everything that says it to a reader: the view (roles for screen readers), the
 * web page and Markdown downloads, the PDF (bookmarks and tags) and the outline panel. None of them has a rule of its own.
 */
import { dict } from '../dict'
import { formatNumber } from './numbering'
import type { Block, ListMarker, Paragraph, RunLangs, RunStyle } from './types'

/** the level of a heading, 1 to 9 (outline levels 0-8; 9 is body text); undefined: no heading. An output caps it. */
export function headingLevel(p: Paragraph): number | undefined {
  const o = p.ps.outline
  return o !== undefined && o >= 0 && o <= 8 ? o + 1 : undefined
}

export interface ListItem {
  bullet: boolean
  depth: number
  label: string
  /** the number HTML and Markdown can give the item (undefined: its marker is one they cannot number by) */
  n?: number
  type?: string
  delim: '.' | ')'
}

const TYPES: Record<string, string> = dict({ decimal: '1', lowerLetter: 'a', upperLetter: 'A', lowerRoman: 'i', upperRoman: 'I' })

/** the paragraph as a list item: its marker, and how deep it is (by its indent: 36 pt a level) */
export function listItem(p: Paragraph): ListItem | null {
  if (!p.marker) return null
  const label = p.marker.text.trim()
  const m = /^([\da-zA-Z]+)([.)])$/.exec(label)
  const bullet = !label || (p.lst ? p.lst === 'bullet' : !/^[\da-zA-Z]{1,4}[.)]$/.test(label))
  const item: ListItem = { bullet, depth: Math.max(0, Math.round(((p.ps.indL ?? 36) - 36) / 36)), label, delim: m?.[2] === ')' ? ')' : '.' }
  if (bullet || !m) return item
  const num = p.marker.num
  if (num) {
    if (TYPES[num.fmt] && formatNumber(num.n, num.fmt) === m[1]) return { ...item, n: num.n, type: TYPES[num.fmt] }
  } else if (/^\d+$/.test(m[1])) return { ...item, n: Number(m[1]), type: '1' }
  return item
}

/** an item's place: its level (1 the top), and which of how many items of its list at that level it is */
export interface ListPlace {
  level: number
  pos: number
  size: number
}

/**
 * The places of the list items among `blocks` (a body, a cell, a header: a table's cells are asked for on their own),
 * by marker (a paragraph copied to show a note's number keeps it). A heading with a number is a heading, not an item.
 * Items of one list (w:numId) stay one set across what stands between them, until an item of a level above, or, of a
 * numbered list, a number that starts over; a heading ends the sets of bullets.
 */
export function listPlaces(blocks: Block[]): Map<ListMarker, ListPlace> {
  const places = new Map<ListMarker, ListPlace>()
  interface Set_ {
    level: number
    bullet: boolean
    items: ListMarker[]
  }
  /** the open sets of each list, the outermost first, and how many headings there were when it was last looked at */
  const lists = new Map<string, { open: Set_[]; headings: number }>()
  let headings = 0
  const close = (s: Set_) => s.items.forEach((m, i) => places.set(m, { level: s.level, pos: i + 1, size: s.items.length }))
  for (const b of blocks) {
    if (b.t !== 'p') continue
    if (headingLevel(b)) {
      // (the bullet sets it ends are closed when their list is next looked at: nothing joins them until then, and to
      // visit every list at every heading takes the square of their number)
      headings++
      continue
    }
    const item = listItem(b)
    if (!item) continue
    const id = b.marker!.list ?? ''
    let of = lists.get(id)
    if (!of) lists.set(id, (of = { open: [], headings }))
    const open = of.open
    if (of.headings !== headings) {
      of.headings = headings
      while (open.length && open[open.length - 1].bullet) close(open.pop()!)
    }
    // (nine levels, as Word has: a file cannot nest what is made of them without end)
    const level = Math.min(9, item.depth + 1)
    while (open.length && open[open.length - 1].level > level) close(open.pop()!)
    let set = open[open.length - 1]
    if (set?.level === level) {
      const last = set.items[set.items.length - 1].num
      if (b.marker!.num && last && b.marker!.num.n <= last.n) {
        close(open.pop()!)
        set = undefined!
      }
    }
    if (set?.level !== level) open.push((set = { level, bullet: item.bullet, items: [] }))
    set.items.push(b.marker!)
  }
  for (const { open } of lists.values()) open.forEach(close)
  return places
}

/** the leading rows marked as header rows (w:tblHeader): repeated on each page, and the column headers of the rest */
export function headerRows(rows: { header?: boolean }[]): number {
  let n = 0
  while (n < rows.length && rows[n].header) n++
  return n
}

/** a language tag as it may go into a `lang` attribute or a PDF: the shape of BCP 47, else nothing */
export const cleanLang = (tag: string | undefined): string | undefined => (tag && /^[A-Za-z]{2,8}(-[A-Za-z0-9]{1,8})*$/.test(tag) ? tag : undefined)

const EAST_ASIAN = /[\u1100-\u11ff\u2e80-\u9fff\ua960-\ua97f\uac00-\ud7ff\uf900-\ufaff\uff00-\uffef]/
const RIGHT_TO_LEFT = /[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]/

/**
 * A text run's style as it says its language: `lang` alone, the one of the script its `text` is written in, and only
 * where it differs from the document's (`doc`: that of its default text).
 */
export function spoken(s: RunStyle, text: string, doc: RunLangs): RunStyle {
  if (s.lang === undefined && s.langEa === undefined && s.langBidi === undefined) return s
  const { lang, langEa, langBidi, ...rest } = s
  const own = cleanLang(RIGHT_TO_LEFT.test(text) ? langBidi : EAST_ASIAN.test(text) ? langEa : lang)
  return own && own.toLowerCase() !== doc.lang?.toLowerCase() ? { ...rest, lang: own } : rest
}

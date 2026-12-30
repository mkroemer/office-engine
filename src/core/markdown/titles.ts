/**
 * The titles of links and pictures (`[text](address "title")`) on their way from one Markdown file into another. In its
 * own file a title is in the source text its mark leads to (see `Run.mk`), and that mark says nothing anywhere else. So
 * what is copied carries the title itself, as one more mark: `l:` (a link) or `p:` (a picture), which address it was
 * the title of, and the title.
 */
import { cleanAddress, cleanAlt } from '../docx/away'
import { hash128, hexOf } from '../hash'
import { safeHref } from '../url'
import type { Construct } from './tree'

/** longer than any title is: what may come with a paste ends somewhere */
const MAX_TITLE = 10_000
const MARK = /^([lp]):([\da-f]{8}):([\w.!*'()%-]+)$/

/** what tells one address from another: with another one, the link or the picture is not the one the title was of */
const addressKey = (address: string) => hexOf(hash128(address), 8)

/** the mark that says the title; undefined: there is none to say */
export function titleMark(kind: 'l' | 'p', address: string | undefined, title: string | null | undefined): string | undefined {
  const clean = cleanAlt(title ?? '').slice(0, MAX_TITLE)
  if (!address || !clean.trim()) return undefined
  // (cut in the middle of a pair, half of it is left)
  return `${kind}:${addressKey(address)}:${encodeURIComponent(cleanAlt(clean)).replace(/~/g, '%7E')}`
}

/** the marks, of all that `mk` holds, that say a title */
export const titleMarks = (mk: string | undefined): string[] => (mk ? mk.split(' ').filter((x) => MARK.test(x)) : [])

/** the title that `mk` says of the link or the picture at `address` */
export function titleIn(mk: string | undefined, kind: 'l' | 'p', address: string | undefined): string | undefined {
  if (!mk || !address) return undefined
  for (const x of mk.split(' ')) {
    const m = MARK.exec(x)
    if (m?.[1] !== kind || m[2] !== addressKey(address)) continue
    try {
      return cleanAlt(decodeURIComponent(m[3])).slice(0, MAX_TITLE) || undefined
    } catch {
      // (not written by us)
    }
  }
  return undefined
}

/** of the constructs of a file, those with a title: the mark of each, and the one that says its title */
export function titlesOf(table: Map<string, Construct>): Record<string, string> | undefined {
  const out: Record<string, string> = {}
  for (const [id, c] of table) {
    if (!c.title || !c.target) continue
    const mark = c.kind === 'picture' ? titleMark('p', cleanAddress(c.target), c.title) : titleMark('l', safeHref(c.target), c.title)
    if (mark) out[id] = mark
  }
  return Object.keys(out).length ? out : undefined
}

/** a title as it is written after an address, with its quotes */
export const quoted = (title: string, cell = false, html = false): string => {
  // (`&amp;` and not `\&`: a reader may look for `&copy;` before it looks at backslashes. In a block of HTML those say nothing)
  const signs = title.replace(/&(?=#?[a-z\d]+;)/gi, '&amp;')
  const text = html ? signs.replace(/[\\"`$<>]/g, (c) => `&#${c.charCodeAt(0)};`) : signs.replace(/[\\"`$<]/g, '\\$&')
  return ` "${cell ? text.replace(/\|/g, '\\|') : text}"`
}

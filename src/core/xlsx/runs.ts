/**
 * Replacing in a text that has parts with fonts of their own (rich text): the words that stay keep their parts, the
 * new text is in the part of the first character it replaces. On the content of `<is>` / `<si>` itself, so that all a
 * part says of its font stays as the file has it.
 */
import { escText, isNode, kidsOf, parseRaw, serialize, textContent, type RNode } from '../raw'

/**
 * The content of `<is>` once `places` (positions in the cell's text `text`, apart from each other) say `by`.
 * Undefined: the cell is a plain text then, or `xml` says another text than the cell.
 */
export function replaceInRuns(xml: string, text: string, places: [number, number][], by: string): string | undefined {
  // (phonetic guides count characters of the text they were made for: they go, as they do when a text is typed)
  const parts = parseRaw(xml)
    .filter((n): n is RNode => isNode(n) && (n.q === 'r' || n.q === 't'))
    .map((n) => {
      const pr = n.q === 'r' ? kidsOf(n, 'rPr')[0] : undefined
      const t = n.q === 't' ? n : kidsOf(n, 't')[0]
      return { pr: pr ? serialize(pr) : '', t: t ? decode(textContent(t)) : '' }
    })
  if (parts.map((p) => p.t).join('') !== text) return undefined
  // (from the last place on, so that the positions of the others stay)
  for (const [from, to] of [...places].sort((a, b) => b[0] - a[0])) {
    let at = 0
    let put = false
    for (const p of parts) {
      const end = at + p.t.length
      if (end > from && at < to) {
        p.t = p.t.slice(0, Math.max(0, from - at)) + (put ? '' : by) + p.t.slice(Math.min(p.t.length, to - at))
        put = true
      }
      at = end
    }
  }
  const left = parts.filter((p) => p.t)
  if (!left.some((p) => p.pr)) return undefined
  return left.map((p) => `<r>${p.pr}<t xml:space="preserve">${escText(encode(p.t))}</t></r>`).join('')
}

/** `_xHHHH_` as the characters they stand for, and back */
const decode = (s: string) => s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, h: string) => String.fromCharCode(parseInt(h, 16)))
const encode = (s: string) => s.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_').replace(/[\u0000-\u0008\u000b-\u001f\uFFFE\uFFFF]/g, (ch) => `_x${ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`)

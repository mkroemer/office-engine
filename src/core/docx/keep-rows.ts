/**
 * "Keep with next" in tables, by one rule for the PDF (`layout/flow.ts`) and the view (`react/docx/paginate.ts`), each
 * with the heights it measured. A row keeps with the next when the first paragraph of its first cell does (as
 * LibreOffice reads Word's tables; other cells' paragraphs do not count).
 */
import { gone, goneRow } from './hidden'
import { isHidden } from './table-look'
import type { Table } from './types'

/** header rows are repeated at the top of following pages only while they leave most of one (`pageH`: its text height) */
export const repeatsHead = (headH: number, pageH: number) => headH < pageH / 2

export function rowKeepsNext(t: Table, r: number): boolean {
  const blocks = t.rows[r]?.cells[0]?.blocks
  const first = blocks?.find((_, i) => !gone(blocks, i))
  return first?.t === 'p' && !!first.ps.keepNext
}

/**
 * Of each row, whether it keeps with what comes after it. Rows that keep together, with the row after them, and are
 * higher than `limit` (a page) are let go. `tied`: rows that are not cut from the next one anyway (a merged cell).
 */
export function keptRows(t: Table, h: (r: number) => number, limit: number, tied?: (r: number) => boolean): boolean[] {
  const keeps: boolean[] = []
  // (a row that is not there goes with the one before it)
  for (let r = 0; r < t.rows.length; r++) keeps.push(goneRow(t, r) || isHidden(t.rows[r]) ? !!keeps[r - 1] : rowKeepsNext(t, r) || !!tied?.(r))
  // (rows after the header rows have those above them on a page they begin)
  let head = 0
  let headH = 0
  while (head < t.rows.length && t.rows[head].header) headH += h(head++)
  if (head === t.rows.length || !repeatsHead(headH, limit)) headH = 0
  for (let s = 0, e = 0; s < keeps.length; s = ++e) {
    let need = s >= head ? headH : 0
    need += h(s)
    while (keeps[e] && e + 1 < keeps.length) need += h(++e)
    if (need > limit + 0.01) keeps.fill(false, s, e + 1)
  }
  return keeps
}

/**
 * The row a part of a table that starts with row `from` has to end before, so that rows kept together are on one page:
 * the first such run that does not fit `room`. Undefined: the part ends where the room does. The run at `from` itself
 * is not asked to move at the top of a page. `h`: what is left of a row; `after`: what follows the table needs beside
 * rows kept with it.
 */
export function keepBreak(keeps: boolean[], h: (r: number) => number, from: number, room: number, atTop: boolean, after = 0): number | undefined {
  for (let s = from, y = 0; s < keeps.length && y <= room + 0.01; ) {
    let e = s
    let run = h(s)
    while (keeps[e] && e + 1 < keeps.length) run += h(++e)
    const need = run + (keeps[e] ? after : 0)
    if ((e > s || keeps[e]) && y + need > room + 0.01 && (s > from || !atTop)) return s
    y += run
    s = e + 1
  }
  return undefined
}

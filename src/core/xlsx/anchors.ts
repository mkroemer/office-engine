/**
 * Pictures, charts and shapes on the cells of a sheet. A two-cell anchor says two cells and how far into each; what it
 * does when they change is `editAs`: `twoCell` (the default) goes and grows with its cells, `oneCell` goes with its
 * first cell and keeps its size, `absolute` stays where it is. For the last two the corners mean something only with the
 * row heights and column widths they were written for, so a sheet with a drawing keeps those (`SheetData.measure`: as
 * the file was read, rows and columns inserted or deleted since put in or taken out). Sizes changed, rows hidden or
 * filtered leave the parts as they are: the corners are fitted to the sizes of now where they are read, saved and
 * copied, so that nothing is to be undone and two copies of a room write the same.
 */
import { MAX_COL, MAX_ROWS } from './limits'
import type { SheetData } from './workbook'

const EMU_PER_PX = 9525
const EMU_PER_PT = 12700

/** the sizes of the rows or columns of a sheet, in EMU: `def` but for those of `spans` (`[from, to, size]`, apart, in order) */
export class Lines {
  /** what the spans before each one take more than as many lines of the default size */
  private readonly more: number[] = []
  constructor(readonly def: number, readonly spans: readonly (readonly [number, number, number])[], readonly count: number) {
    let acc = 0
    for (const [a, b, size] of spans) {
      this.more.push(acc)
      acc += (b - a + 1) * (size - def)
    }
  }

  /** the last span that begins at or before line `i` */
  private span(i: number): number {
    let lo = 0
    let hi = this.spans.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (this.spans[mid][0] <= i) lo = mid + 1
      else hi = mid
    }
    return lo - 1
  }

  size(i: number): number {
    const s = this.spans[this.span(i)]
    return s && i <= s[1] ? s[2] : this.def
  }

  start(i: number): number {
    const k = this.span(i - 1)
    if (k < 0) return i * this.def
    const [a, b, size] = this.spans[k]
    return i * this.def + this.more[k] + (Math.min(i - 1, b) - a + 1) * (size - this.def)
  }

  /** how far from the start of the sheet `off` into line `i` is (into a hidden one: not at all) */
  pos(i: number, off: number): number {
    return this.start(i) + (this.size(i) ? off : 0)
  }

  /** the line `at` falls in, and how far into it */
  find(at: number): [number, number] {
    // (past the last line with a size where the others have none: the line after it, not the last of the sheet)
    if (!this.def && at >= this.start(this.count - 1)) {
      let k = this.spans.length - 1
      while (k >= 0 && !this.spans[k][2]) k--
      const i = k < 0 ? 0 : Math.min(this.spans[k][1] + 1, this.count - 1)
      return [i, Math.max(0, at - this.start(i))]
    }
    let lo = 0
    let hi = this.count - 1
    while (lo < hi) {
      const mid = Math.ceil((lo + hi) / 2)
      if (this.start(mid) <= at) lo = mid
      else hi = mid - 1
    }
    return [lo, Math.max(0, at - this.start(lo))]
  }

  /** with `n` lines put in (n > 0) or taken out (n < 0) at `at`; `of`: the sizes of those put in */
  shifted(at: number, n: number, of: Lines): Lines {
    const out: [number, number, number][] = []
    const keep = (a: number, b: number, size: number) => {
      if (a <= b && a < this.count && size !== this.def) out.push([a, Math.min(b, this.count - 1), size])
    }
    for (const [a, b, size] of this.spans) {
      keep(a, Math.min(b, at - 1), size)
      const from = Math.max(a, n < 0 ? at - n : at)
      keep(from + n, b + n, size)
    }
    for (let i = at; i < at + Math.min(n, MAX_COL); i++) keep(i, i, of.size(i))
    return new Lines(this.def, out.sort((a, b) => a[0] - b[0]), this.count)
  }
}

export interface Measure {
  row: Lines
  col: Lines
}

/**
 * The sizes the sheet says now: rows by their heights and columns by their widths, the hidden ones none. Not the
 * heights a view works out for wrapped text: those differ from one machine to the next, and so would what is saved.
 */
export function measureOf(d: SheetData): Measure {
  const usual = d.defaultRowH * EMU_PER_PX
  // (the size of a row nothing is said of: none where the sheet hides what its file does not list)
  const defRow = d.zeroHeight ? 0 : usual
  const rows: [number, number, number][] = []
  for (const [r, a] of d.rowAttrs) {
    const size = d.rowHidden(r, a) ? 0 : a.ht !== undefined ? Math.round(a.ht * EMU_PER_PT) : usual
    if (size !== defRow) rows.push([r, r, size])
  }
  const cols: [number, number, number][] = []
  let next = 0
  for (const c of [...d.colInfo].sort((a, b) => a.min - b.min)) {
    // (ranges of columns that overlap, as a file may have them: the first says)
    const from = Math.max(c.min, next)
    if (from > c.max) continue
    next = c.max + 1
    if (c.w !== d.defaultColW) cols.push([from, c.max, c.w * EMU_PER_PX])
  }
  return { row: new Lines(defRow, rows.sort((a, b) => a[0] - b[0]), Math.max(d.rowLimit, MAX_ROWS)), col: new Lines(d.defaultColW * EMU_PER_PX, cols, MAX_COL) }
}

export interface Corner {
  /** the line and the offset into it, EMU */
  i: number
  off: number
}

export type EditAs = 'oneCell' | 'absolute'

/**
 * Where the two corners of an anchor on `axis` belong now, written for the sizes `was`; undefined when they are there
 * already. `moved`: rows / columns were inserted or deleted at `at` since `was` was written for (`now` has them).
 */
export function fitSpan(as: EditAs, from: Corner, to: Corner, was: Lines, now: Lines, moved?: { at: number; delta: number }): [Corner, Corner] | undefined {
  const a = was.pos(from.i, from.off)
  const b = was.pos(to.i, to.off)
  const corner = (at: number): Corner => {
    const [i, off] = now.find(at)
    return { i, off }
  }
  let first = from
  if (as === 'absolute') {
    if (moved || now.pos(from.i, from.off) !== a) first = corner(a)
  } else if (moved) {
    const gone = moved.delta < 0 && from.i >= moved.at && from.i < moved.at - moved.delta
    const i = gone ? moved.at : from.i >= moved.at ? from.i + moved.delta : from.i
    first = { i: Math.max(0, Math.min(i, now.count - 1)), off: gone ? 0 : from.off }
  }
  const end = as === 'absolute' ? b : now.pos(first.i, first.off) + (b - a)
  const last = !moved && now.pos(to.i, to.off) === end ? to : corner(end)
  const same = (x: Corner, y: Corner) => x.i === y.i && x.off === y.off
  return same(first, from) && same(last, to) ? undefined : [first, last]
}

const text = (xml: string, tag: string) => new RegExp(`<((?:[\\w.-]+:)?)${tag}>\\s*(-?\\d+)\\s*</\\1${tag}>`).exec(xml)?.[2]
const put = (xml: string, tag: string, v: number) => xml.replace(new RegExp(`(<((?:[\\w.-]+:)?)${tag}>)\\s*-?\\d+\\s*(</\\2${tag}>)`), `$1${v}$3`)

/** what `editAs` of the opening tag of a two-cell anchor says, where that is not the default */
export const editAsOf = (xml: string): EditAs | undefined => /^[^>]*?\seditAs\s*=\s*["'](oneCell|absolute)["']/.exec(xml)?.[1] as EditAs | undefined

/**
 * The drawing part `xml`, written for the sizes `was`, with the corners of the anchors that do not follow their cells
 * fitted to `now`. With `moved`, rows or columns were inserted or deleted: the anchors that do follow them are `other`'s.
 */
export function fitDrawing(xml: string, was: Measure, now: Measure, moved?: { axis: 'row' | 'col'; at: number; delta: number }, other: (xml: string) => string = (x) => x): string {
  // (in pieces that each begin with an anchor: read once, however the part is made)
  return xml
    .split(/(?=<(?:[\w.-]+:)?(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)\b)/)
    .map((piece) => {
      const as = /^<(?:[\w.-]+:)?twoCellAnchor\b/.test(piece) ? editAsOf(piece) : undefined
      if (!as) return other(piece)
      let out = piece
      const block = (name: string) => new RegExp(`<((?:[\\w.-]+:)?)${name}>[\\s\\S]*?</\\1${name}>`).exec(out)?.[0]
      for (const axis of moved ? [moved.axis] : (['row', 'col'] as const)) {
        const [from, to] = [block('from'), block('to')]
        const read = (x: string | undefined): Corner | undefined => {
          const i = x && text(x, axis)
          return i === undefined || i === '' ? undefined : { i: Math.min(Number(i), was[axis].count - 1), off: Number(text(x!, axis + 'Off') ?? 0) }
        }
        const [a, b] = [read(from), read(to)]
        if (!a || !b || a.i < 0 || b.i < 0) continue
        const fit = fitSpan(as, a, b, was[axis], now[axis], moved)
        if (!fit) continue
        const write = (x: string, c: Corner) => put(put(x, axis, c.i), axis + 'Off', c.off)
        out = out.replace(from!, () => write(from!, fit[0])).replace(to!, () => write(to!, fit[1]))
      }
      return out
    })
    .join('')
}

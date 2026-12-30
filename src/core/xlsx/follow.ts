/**
 * What else in a workbook points at the cells of a sheet, besides formulas: filters, links, validations, conditional
 * formats and page breaks of the sheet itself (and, on the other sheets, the formulas of their conditional formats and
 * validations and the locations of their links, which may name it); the ones Excel 2010 and later keep in a sheet's
 * extension list (x14 validations, conditional formats, sparklines); defined names (named ranges, print areas),
 * tables, pivot tables and the source of their cache, the anchors of pictures and charts, the cells a chart draws, the
 * cells form controls and shapes are linked to.
 *
 * THIS FILE IS THE LIST OF THOSE PLACES for a move and a sort: `HOLDERS`, `REF_ATTR`, `FORMULAS` and the walk over a
 * sheet's XML (`followNodes`), and `followParts` for the other parts. What moves them is a `Transform` (rows / columns
 * inserted or deleted, a sheet renamed or deleted, a range moved, rows sorted), which `rewriteFor` turns into the few
 * questions the walk asks. A new place that holds references in a sheet or a part is one entry here.
 * Two things still go beside the walk: the validations the model holds are asked about by `followValidations` for a
 * move, but rows / columns inserted or deleted, renames and deletions rewrite them beside it (`shiftValidations`,
 * `mapValidations`); and a duplicated sheet's own name is rewritten by `duplicateXml`, which has its own list of
 * elements. Comments, which are the editor's, move with their cells there.
 *
 * Left as the file has it, on purpose: the references of other workbooks (`xl/externalLinks`: they name cells of
 * files we do not hold), scenarios' `inputCells` and consolidation `dataRef`s (rare, and a deleted cell cannot be
 * told from a moved one without the scenario's own sheet).
 */
import { fitDrawing, type Measure } from './anchors'
import { byTop, originOf } from './cond-area'
import { relsPathFor, type OpcPackage, type Rel } from '../opc'
import { decodeEntities } from '../xml'
import { escAttr, escText, getAttr, isNode, kidOf, kidsOf, local, parseRaw, prefixOf, rootEl, serialize, setAttr, textContent, el, type RChild, type RNode } from '../raw'
import { columnRenamer, dropSheetInFormula, moveRefsInFormula, refsIn, renameSheetInFormula, shiftFormula, shiftName, translateFormula, type ColumnRename, type MoveOp } from './formula'
import { quoteSheet } from './formula/refs'
import { runsOf } from './filtered'
import type { Range } from './types'
import { colName, decodeColumn, encodeColumn, MAX_COL, MAX_ROWS, parseRef } from './workbook'

/** rows or columns inserted (delta > 0) or deleted (delta < 0) at `at` */
export interface Shift {
  axis: 'row' | 'col'
  at: number
  delta: number
  /** the sheet's `rowLimit`, where it is not Excel's */
  rows?: number
}

/** the last row / column of the sheet of a shift */
const lastOf = (s: Shift, axis = s.axis) => (axis === 'row' ? s.rows ?? MAX_ROWS : MAX_COL) - 1

/** a part rewritten by an edit: its text before and after (undoing puts the first back) */
export interface PartEdit {
  path: string
  prev: string
  next: string
}

/** index after the shift; null when it is among those deleted */
function shiftIndex(x: number, s: Shift): number | null {
  if (s.delta >= 0) return x >= s.at ? x + s.delta : x
  return x < s.at ? x : x < s.at - s.delta ? null : x + s.delta
}

/** inclusive span after the shift (an insert inside it widens it, a delete narrows it); null when all of it is deleted */
function shiftSpan(a: number, b: number, s: Shift, max: number): [number, number] | null {
  if (s.delta >= 0) {
    if (a >= s.at) a += s.delta
    if (b >= s.at) b += s.delta
    return a > max ? null : [a, Math.min(b, max)]
  }
  const end = s.at - s.delta
  if (b < s.at) return [a, b]
  if (a >= end) return [a + s.delta, b + s.delta]
  const na = a < s.at ? a : s.at
  const nb = b < end ? s.at - 1 : b + s.delta
  return nb < na ? null : [na, nb]
}

const RANGE = /^\$?([A-Za-z]{1,3})\$?(\d{1,10})(?::\$?([A-Za-z]{1,3})\$?(\d{1,10}))?$/

/** One range of a list (`A1`, `B2:C9`) after the shift; null when deleted; the text itself when it is not a range. */
function shiftRange(text: string, s: Shift): string | null {
  const m = RANGE.exec(text)
  if (!m) return text
  const [r0, c0] = parseRef(`${m[1].toUpperCase()}${m[2]}`)
  const [r1, c1] = m[3] ? parseRef(`${m[3].toUpperCase()}${m[4]}`) : [r0, c0]
  const rows = s.axis === 'row' ? shiftSpan(r0, r1, s, lastOf(s)) : ([r0, r1] as [number, number])
  const cols = s.axis === 'col' ? shiftSpan(c0, c1, s, lastOf(s)) : ([c0, c1] as [number, number])
  if (!rows || !cols) return null
  const a = `${colName(cols[0])}${rows[0] + 1}`
  const b = `${colName(cols[1])}${rows[1] + 1}`
  return m[3] || a !== b ? `${a}:${b}` : a
}

/** A list of ranges (`sqref`, `ref`: space separated) after the shifts; null when none is left. */
export function shiftSqref(text: string, shifts: Shift[]): string | null {
  let parts = text.trim().split(/\s+/)
  for (const s of shifts) parts = parts.flatMap((p) => shiftRange(p, s) ?? [])
  return parts.length ? parts.join(' ') : null
}

/** a change of where cells are, or of what their sheet is called: what every place in the list follows */
export type Transform =
  /** rows / columns of `sheet`: what is on them when it is the one walked, and what names them wherever it is */
  | { kind: 'shift'; sheet: string; shift: Shift }
  | { kind: 'rename'; from: string; to: string }
  /** the sheet is deleted; `order`: the sheets' names in the order of the tabs, the deleted one among them */
  | { kind: 'drop'; sheet: string; order?: readonly string[] }
  /** a range cut and pasted */
  | { kind: 'move'; move: MoveOp }
  /** the rows of `range` of `sheet` sorted: row `i` of the range goes to row `to[i]` of it */
  | { kind: 'sort'; sheet: string; range: Range; to: number[] }
  /** columns of tables renamed or gone, tables gone: what names them follows (see `columnRenamer`) */
  | { kind: 'columns'; renames: ColumnRename[] }

/**
 * How an element is on its cells, which is what decides whether it follows a move or a sort:
 * - `rule`: a property each cell has, whose formulas read relative to the first of them (conditional formats,
 *   validations): the cells that move take it along, those that stay keep it
 * - `cell`: a property each cell has, without such formulas (ignored errors, watches, sparklines)
 * - `link`: as `cell`, and a sort takes it with its row too (hyperlinks), as it does a `rule`
 * - `block`: said of a block as a whole (filters, sort states, protected ranges, tables…): it follows rows and columns
 *   inserted and deleted, and is left where it is by a move or a sort
 */
export type Kind = 'rule' | 'cell' | 'link' | 'block'

/** elements that say which cells they are on (by attribute `REF_ATTR`, or by a child `<xm:sqref>`): any other is a `block` */
const HOLDERS: Record<string, Kind> = {
  conditionalFormatting: 'rule', dataValidation: 'rule', hyperlink: 'link', ignoredError: 'cell', cellWatch: 'cell', sparkline: 'cell',
}
/** elements naming the cells they apply to, by the attribute that does */
const REF_ATTR: Record<string, string> = {
  autoFilter: 'ref', sortState: 'ref', sortCondition: 'ref', hyperlink: 'ref', dataValidation: 'sqref', conditionalFormatting: 'sqref', protectedRange: 'sqref',
  ignoredError: 'sqref', cellWatch: 'r',
}
/**
 * lists that go when their last entry does (a list without one is not valid), and the attribute counting the entries.
 * (`conditionalFormattings`, `sparklines` and `sparklineGroups` are those of the extension list: x14.)
 */
const LISTS: Record<string, string | undefined> = {
  hyperlinks: undefined, dataValidations: 'count', protectedRanges: undefined, ignoredErrors: undefined, rowBreaks: 'count', colBreaks: 'count',
  cellWatches: undefined, conditionalFormattings: undefined, sparklines: undefined, sparklineGroups: undefined,
}
/**
 * elements whose text is a formula. In the extension list (x14) a formula is `<xm:f>`, also inside `<x14:formula1>` and
 * `<x14:cfvo>`: an element that holds elements is not the formula, its `<xm:f>` is.
 */
const FORMULAS = new Set(['formula', 'formula1', 'formula2', 'f'])

/**
 * Where (a part of) an element is after a change: on which cells of which sheet, and how its formulas read there.
 * `first`: the cells its formulas read relative to, where the change may have cut a rule in pieces.
 */
export interface Piece {
  sheet: string
  areas: string
  formula: (text: string) => string
  first?: Range
  /** of an element cut in pieces, this one went with the cells moved: what names it gets a new one (`renew`) */
  renew?: (id: string) => string
}

/** what the walk asks of a change. `home`: the sheet that holds what is asked about, as it is called before the change */
export interface Rewrite {
  formula(text: string, home: string): string
  /** the text of a defined name, whose relative parts are not cells (`shiftName`) */
  name(text: string): string
  /**
   * `leaves`: whether this element can go to another sheet (else it stays when its cells do). `safe`: written for the
   * top-left-most cells, a formula of the rule would read before the sheet's first row or column (see `lost`)
   */
  /** `byCorner`: a conditional format, whose formulas are written for the first cell of `originOf`, not of the range listed first */
  place(areas: string, home: string, kind: Kind, leaves: boolean, safe?: boolean, byCorner?: boolean): Piece[]
  /** the location of a link to a place (`outside`: in another file, beside an address); null: the link goes */
  location(text: string, home: string, outside: boolean): string | null
  /** a page break above row / left of column `id` of `home` */
  brk(id: number, axis: 'row' | 'col', home: string): number
  /** the data of a pivot cache: cells of a sheet */
  source(sheet: string, ref: string): { sheet: string; ref: string }
  /** what an element that says its cells becomes, word for word, where that is known (a sort taken back, see `toldBy`) */
  told?(xml: string): string[] | undefined
  /** set when a rule stays on its cells though they move (see `sortedRule`): one who takes the change back is to know */
  stayed?: boolean
}

/** the cells a link is split into, at most: as many links as Excel keeps on a sheet */
export const MAX_SPLIT = 65_530

/**
 * The cells of `g`, each as a range of its own, row by row; undefined when they are over `MAX_SPLIT`. A link over
 * several cells that an edit reaches is split into all of them, not into the rectangles left around what was reached:
 * those would depend on the order of two edits that two copies of a room apply in either order.
 */
export function cellsOf(g: Range): Range[] | undefined {
  if ((g.r1 - g.r0 + 1) * (g.c1 - g.c0 + 1) > MAX_SPLIT) return undefined
  const out: Range[] = []
  for (let r = g.r0; r <= g.r1; r++) for (let c = g.c0; c <= g.c1; c++) out.push({ r0: r, c0: c, r1: r, c1: c })
  return out
}

const sameName = (a: string, b: string) => a.toLowerCase() === b.toLowerCase()

const meets = (a: Range, b: Range) => a.r0 <= b.r1 && a.r1 >= b.r0 && a.c0 <= b.c1 && a.c1 >= b.c0

/** what is left of `g` outside `cut`: above it, left and right of it, under it */
export function outside(g: Range, cut: Range): Range[] {
  if (!meets(g, cut)) return [g]
  const out: Range[] = []
  const r0 = Math.max(g.r0, cut.r0)
  const r1 = Math.min(g.r1, cut.r1)
  if (g.r0 < cut.r0) out.push({ r0: g.r0, c0: g.c0, r1: cut.r0 - 1, c1: g.c1 })
  if (g.c0 < cut.c0) out.push({ r0, c0: g.c0, r1, c1: cut.c0 - 1 })
  if (g.c1 > cut.c1) out.push({ r0, c0: cut.c1 + 1, r1, c1: g.c1 })
  if (g.r1 > cut.r1) out.push({ r0: cut.r1 + 1, c0: g.c0, r1: g.r1, c1: g.c1 })
  return out
}

/** the ranges of a list; undefined when one of them is not one (what cannot be read is left as it is) */
export function areasOf(text: string): Range[] | undefined {
  const out: Range[] = []
  for (const part of text.trim().split(/\s+/)) {
    const m = RANGE.exec(part)
    if (!m) return undefined
    const [r0, c0] = parseRef(`${m[1].toUpperCase()}${m[2]}`)
    const [r1, c1] = m[3] ? parseRef(`${m[3].toUpperCase()}${m[4]}`) : [r0, c0]
    out.push({ r0: Math.min(r0, r1), c0: Math.min(c0, c1), r1: Math.max(r0, r1), c1: Math.max(c0, c1) })
  }
  return out
}

const areaText = (g: Range) => {
  const a = `${colName(g.c0)}${g.r0 + 1}`
  const b = `${colName(g.c1)}${g.r1 + 1}`
  return a === b ? a : `${a}:${b}`
}

const as = (sheet: string, areas: string, formula: (text: string) => string): Piece => ({ sheet, areas, formula })

/** the cells rows / columns deleted take with them; inserted: none */
export function deletedBy(s: Shift): Range | undefined {
  if (s.delta >= 0) return undefined
  const end = s.at - s.delta - 1
  return s.axis === 'row' ? { r0: s.at, c0: 0, r1: end, c1: MAX_COL - 1 } : { r0: 0, c0: s.at, r1: lastOf(s, 'row'), c1: end }
}

/** a formula of a rule written for the first cell of `origin`, written for that of `first` */
const writtenFor = (text: string, origin: Range, first: Range) => translateFormula(text, first.r0 - origin.r0, first.c0 - origin.c0)

/** the cells a rule on `areas` is read for, as distances from `first`, the one its formulas are written for */
const sweepOf = (areas: Range[], first: Range) =>
  areas.reduce(
    (s, g) => ({ r0: Math.min(s.r0, g.r0 - first.r0), c0: Math.min(s.c0, g.c0 - first.c0), r1: Math.max(s.r1, g.r1 - first.r0), c1: Math.max(s.c1, g.c1 - first.c0) }),
    { r0: 0, c0: 0, r1: 0, c1: 0 },
  )

/**
 * The areas of a rule, the one with the top-left-most cell first: its formulas are written for the first cell of the
 * first area (so does this app read them). Where no area holds the corner of the box around them all, it is the
 * topmost, of those the leftmost.
 */
const topFirst = (areas: Range[], from?: Range) => {
  // (`from`: the cell the formulas are written for now. An area at or past it goes first where one above or left of it
  // would have them read before the sheet's first row or column)
  const before = (g: Range) => (from && (g.r0 < from.r0 || g.c0 < from.c0) ? 1 : 0)
  return [...areas].sort((a, b) => before(a) - before(b) || byTop(a, b))
}

/** the ranges with those of the same columns that touch or overlap made one, top to bottom */
export function joined(ranges: Range[]): Range[] {
  const out: Range[] = []
  for (const g of ranges.sort((a, b) => a.c0 - b.c0 || a.c1 - b.c1 || a.r0 - b.r0)) {
    const last = out[out.length - 1]
    if (last && last.c0 === g.c0 && last.c1 === g.c1 && g.r0 <= last.r1 + 1) last.r1 = Math.max(last.r1, g.r1)
    else out.push({ ...g })
  }
  return out.sort((a, b) => a.r0 - b.r0 || a.c0 - b.c0)
}

/** the ranges a sort may leave of a rule, at most: a file with a rule on more of them is slow to open, here and in Excel */
const SORTED_MAX = 1000

/**
 * A rule after the rows of `range` were sorted (row `i` of it went to row `to[i]`): each cell takes it along, as it
 * takes its format. Undefined where it is on the same cells as before, as a rule on whole columns of the range is, and
 * where it would be scattered over more than `SORTED_MAX` ranges: that one stays on the cells it is on (`stays`).
 */
function sortedRule(sheet: string, areas: string, range: Range, to: number[], byCorner: boolean | undefined, stays: () => void): Piece | undefined {
  const list = areasOf(areas)
  if (!list) return undefined
  let moved = false
  const inside: Range[] = []
  for (const g of list) {
    if (!meets(g, range)) continue
    const [r0, r1] = [Math.max(g.r0, range.r0), Math.min(g.r1, range.r1)]
    // (on all the rows: in any order they are the same)
    if (r0 === range.r0 && r1 === range.r1) {
      inside.push({ r0, c0: Math.max(g.c0, range.c0), r1, c1: Math.min(g.c1, range.c1) })
      continue
    }
    const rows: number[] = []
    for (let r = r0; r <= r1; r++) rows.push(range.r0 + to[r - range.r0])
    const runs = runsOf(rows)
    if (runs.length !== 1 || runs[0][0] !== r0 || runs[0][1] !== r1) moved = true
    for (const [a, b] of runs) inside.push({ r0: a, c0: Math.max(g.c0, range.c0), r1: b, c1: Math.min(g.c1, range.c1) })
  }
  if (!moved) return undefined
  const next = topFirst(joined([...list.flatMap((g) => outside(g, range)), ...inside]))
  if (next.length > Math.max(SORTED_MAX, list.length)) {
    stays()
    return undefined
  }
  const origin = byCorner ? originOf(list) : list[0]
  return { sheet, areas: next.map(areaText).join(' '), formula: (f) => writtenFor(f, origin, next[0]), first: next[0] }
}

/** whether `next` reads nowhere where `was` read somewhere */
export const lost = (was: string, next: string) => next.split('#REF!').length > was.split('#REF!').length

/**
 * How far from the first cell of a rule another one may keep a reference that the first one loses to the deletion
 * `s`. A relative reference to row `p` reads past the deleted rows from the cell on that is as far down as `p` is
 * before their end (or before them, as far up); the rule may have no cell there but in another range. First come the
 * cells that have all they read on their own side of the deletion, as most of a rule do: they read as far from
 * themselves as before; each kind nearest first. None: a reference that is the same for every cell is lost for all.
 * `was`: the formula as that first cell reads it.
 */
function awayFrom(was: string, first: Range, left: Range[], s: Shift, sheet: string, home: string): number[] {
  const row = s.axis === 'row'
  const end = s.at - s.delta
  const from = row ? first.r0 : first.c0
  /** the cell itself, and where it reads */
  const reads = [from]
  for (const x of refsIn(was)) {
    if (!sameName(x.sheet ?? home, sheet)) continue
    const [a, b, fixedA, fixedB] = row ? [x.r0, x.r1, x.ar0, x.ar1] : [x.c0, x.c1, x.ac0, x.ac1]
    if (fixedA && fixedB && a >= s.at && b < end) return []
    if (!fixedA) reads.push(a)
    if (!fixedB) reads.push(b)
  }
  const out = new Set(reads.flatMap((p) => [end - p, s.at - 1 - p]))
  let [low, high] = [0, 0]
  for (const g of left) {
    const [a, b] = row ? [g.r0 - from, g.r1 - from] : [g.c0 - from, g.c1 - from]
    out.add(a).add(b)
    low = Math.min(low, a)
    high = Math.max(high, b)
  }
  const [top, bottom] = [Math.min(...reads), Math.max(...reads)]
  const apart = (d: number) => (top + d >= end || bottom + d < s.at ? 0 : 1)
  return [...out].filter((d) => d >= low && d <= high).sort((a, b) => apart(a) - apart(b) || Math.abs(a) - Math.abs(b))
}

/**
 * A formula of a rule after the rows or columns `s` were deleted. It is written for the first cell of `origin` before
 * it, and for that of `first`, the first one left, after it; `left`: the cells the rule has left, where they were. A
 * reference the first cell lost may be one that other cells keep, as each reads its own: the formula is then that of
 * such a cell (see `awayFrom`), written for the first one. `A2<>A1` stays that when row 2 goes; where the rule then
 * begins in row 1, there is no cell above to read, and it is `#REF!`.
 */
export function shiftRuleFormula(text: string, origin: Range, first: Range, left: Range[], s: Shift, sheet: string, home: string): string {
  const row = s.axis === 'row'
  const at = (r: number, c: number) => {
    const was = translateFormula(text, r - origin.r0, c - origin.c0)
    return { was, now: shiftFormula(was, { sheet, formulaSheet: home, ...s }) }
  }
  const { was, now } = at(first.r0, first.c0)
  if (s.delta >= 0 || !lost(was, now)) return now
  const place = (r: number, c: number) => (row ? [shiftIndex(r, s), c] : [r, shiftIndex(c, s)])
  const [r1, c1] = place(first.r0, first.c0)
  for (const d of awayFrom(was, first, left, s, sheet, home)) {
    const i = (row ? first.r0 : first.c0) + d
    // (in the column of the first cell where a range has it, else in the nearest of the range)
    const line = left.filter((g) => (row ? i >= g.r0 && i <= g.r1 : i >= g.c0 && i <= g.c1))
    const across = new Set(line.map((g) => (row ? Math.min(Math.max(first.c0, g.c0), g.c1) : Math.min(Math.max(first.r0, g.r0), g.r1))))
    const own = row ? first.c0 : first.r0
    for (const k of [...across].sort((a, b) => Math.abs(a - own) - Math.abs(b - own))) {
      const [r, c] = row ? [i, k] : [k, i]
      const [r2, c2] = place(r, c)
      const other = at(r, c)
      if (r1 === null || c1 === null || r2 === null || c2 === null || lost(other.was, other.now)) continue
      const next = translateFormula(other.now, r1 - r2, c1 - c2)
      if (!lost(text, next)) return next
    }
  }
  return now
}

/** an id made from `old` and the move, in the form of a GUID: the same on every copy that makes the move */
function renewed(old: string, seed: string): string {
  const hex = [1, 2, 3, 4].map((k) => {
    let h = 0x811c9dc5 ^ k
    for (const ch of `${k}\n${old}\n${seed}`) h = Math.imul(h ^ ch.charCodeAt(0), 0x01000193)
    return (h >>> 0).toString(16).padStart(8, '0')
  }).join('').toUpperCase()
  return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}}`
}

export function rewriteFor(t: Transform): Rewrite {
  const same: Rewrite = {
    formula: (text) => text,
    name: (text) => same.formula(text, ''),
    place: (areas, home) => [as(home, areas, (f) => same.formula(f, home))],
    location: (text, home) => same.formula(text, home),
    brk: (id) => id,
    source: (sheet, ref) => ({ sheet, ref }),
  }
  switch (t.kind) {
    case 'shift': {
      const { sheet, shift } = t
      same.formula = (text, home) => shiftFormula(text, { sheet, formulaSheet: home, ...shift })
      same.name = (text) => shiftName(text, { sheet, ...shift })
      same.place = (areas, home, _kind, _leaves, _safe, byCorner) => {
        const own = sameName(home, sheet)
        const next = own ? shiftSqref(areas, [shift]) : areas
        if (next === null) return []
        // A conditional format whose first cell is deleted: its formulas are written for the first cell of those that
        // stay, as it is before the rows move, and then follow them. (No `safe` here: written for other cells than
        // those of `originOf` a formula would be read as if it were written for these.)
        const gone = own && byCorner ? deletedBy(shift) : undefined
        const list = gone && areasOf(areas)
        const left = list && list.flatMap((g) => outside(g, gone!))
        if (!left || !left.length) return [as(home, next, (f) => same.formula(f, home))]
        const [origin, first] = [originOf(list), originOf(left)]
        return [as(home, next, (f) => shiftRuleFormula(f, origin, first, left, shift, sheet, home))]
      }
      same.brk = (id, axis, home) => (axis === shift.axis && sameName(home, sheet) ? (shiftIndex(id, shift) ?? shift.at) : id)
      same.source = (on, ref) => ({ sheet: on, ref: (sameName(on, sheet) ? shiftSqref(ref, [shift]) : null) ?? ref })
      return same
    }
    case 'rename': {
      same.formula = (text) => renameSheetInFormula(text, t.from, t.to)
      same.source = (on, ref) => ({ sheet: sameName(on, t.from) ? t.to : on, ref })
      return same
    }
    case 'drop': {
      same.formula = (text) => dropSheetInFormula(text, t.sheet, t.order)
      // a link to a place on the sheet that is gone leads nowhere: it goes (the text of its cell stays)
      same.location = (text, _home, out) => (out || same.formula(text, '') === text ? text : null)
      return same
    }
    case 'move': {
      const m = t.move
      const from: Range = { r0: m.r0, c0: m.c0, r1: m.r1, c1: m.c1 }
      const to: Range = { r0: m.r0 + m.dr, c0: m.c0 + m.dc, r1: m.r1 + m.dr, c1: m.c1 + m.dc }
      const carried = (g: Range): Range => ({ r0: g.r0 + m.dr, c0: g.c0 + m.dc, r1: g.r1 + m.dr, c1: g.c1 + m.dc })
      same.formula = (text, home) => moveRefsInFormula(text, m, home, home, true)
      // (the relative parts of a defined name say how far from the cell that uses it: cells moved change none of them)
      same.name = (text) => moveRefsInFormula(text, m, '', '', true, undefined, (a) => a.ar0 && a.ac0 && a.ar1 && a.ac1)
      same.location = (text, home, out) => (out ? text : same.formula(text, home))
      const seed = [m.from, m.to, m.r0, m.c0, m.r1, m.c1, m.dr, m.dc].join(',')
      same.place = (areas, home, kind, leaves, safe, byCorner) => {
        const list = areasOf(areas)
        // (a rule's formulas are read for every cell it is on: what they read is judged over all of them)
        // (the cell the rule's formulas are written for now)
        const origin = list && (byCorner ? originOf(list) : list[0])
        const rule = kind === 'rule' && list ? { list, sweep: sweepOf(list, origin!) } : undefined
        const stays = [as(home, areas, (f) => (rule ? moveRefsInFormula(f, m, home, home, true, rule.sweep) : same.formula(f, home)))]
        if (kind === 'block' || !list) return stays
        const here = sameName(home, m.from) && (leaves || sameName(m.from, m.to))
        const there = sameName(home, m.to)
        if (!(here && list.some((g) => meets(g, from))) && !(there && list.some((g) => meets(g, to)))) return stays
        // the cells cut take what is on them along; what was on the cells pasted over is gone with them
        const left = list.flatMap((g) => {
          let out = here ? outside(g, from) : [g]
          if (there) out = out.flatMap((x) => outside(x, to))
          return out
        })
        const taken = here ? list.filter((g) => meets(g, from)).map((g) => ({ r0: Math.max(g.r0, from.r0), c0: Math.max(g.c0, from.c0), r1: Math.min(g.r1, from.r1), c1: Math.min(g.c1, from.c1) })) : []
        // each piece on its own: its formulas written for its first cell, and judged over its cells (where they were)
        const piece = (cells: Range[], sheet: string, after: Range[]): Piece => {
          const first = cells[0]
          const sweep = kind === 'rule' ? sweepOf(cells, first) : undefined
          const formula = (f: string) => moveRefsInFormula(kind === 'rule' ? writtenFor(f, origin!, first) : f, m, sheet, home, true, sweep)
          return { ...as(sheet, after.map(areaText).join(' '), formula), first: after[0] }
        }
        const out: Piece[] = []
        // (a link is on one range, never on a list of them: an element for each, of its cells: see `cellsOf`)
        const each = (cells: Range[]) => (kind === 'link' ? cells.flatMap((g) => cellsOf(g) ?? [g]).map((g) => [g]) : cells.length ? [cells] : [])
        for (const part of each(left)) {
          const cells = kind === 'rule' ? topFirst(part, safe ? origin : undefined) : part
          out.push(piece(cells, home, cells))
        }
        for (const part of each(taken)) {
          const cells = kind === 'rule' ? topFirst(part, safe ? origin : undefined) : part
          out.push({ ...piece(cells, m.to, cells.map(carried)), ...(left.length ? { renew: (id: string) => renewed(id, seed) } : {}) })
        }
        // (the pieces merged into one element are written for the first cell of the first of them)
        return out.sort((a, b) => a.first!.r0 - b.first!.r0 || a.first!.c0 - b.first!.c0)
      }
      same.source = (on, ref) => {
        const g = areasOf(ref)
        const whole = sameName(on, m.from) && g?.length === 1 && g[0].r0 >= from.r0 && g[0].r1 <= from.r1 && g[0].c0 >= from.c0 && g[0].c1 <= from.c1
        return whole ? { sheet: m.to, ref: areaText(carried(g![0])) } : { sheet: on, ref }
      }
      return same
    }
    case 'columns': {
      const rename = columnRenamer(t.renames)
      same.formula = (text) => rename(text)
      return same
    }
    case 'sort': {
      const { sheet, range, to } = t
      same.place = (areas, home, kind, _leaves, safe, byCorner) => {
        const stays = () => void (same.stayed = true)
        // (`safe`: where they would go its formulas read before the first row)
        if (kind === 'rule' && sameName(home, sheet)) return [(safe ? stays() : sortedRule(home, areas, range, to, byCorner, stays)) ?? as(home, areas, (f) => f)]
        const list = kind === 'link' && sameName(home, sheet) ? areasOf(areas) : undefined
        const moves = (r: number) => r >= range.r0 && r <= range.r1 && to[r - range.r0] !== r - range.r0
        // (what is on a cell of the sorted ones goes with its row; what is beside them stays. A link over more cells,
        // one of which moves, is split into its cells: see `cellsOf`)
        let moved = false
        const next = list?.flatMap((g) => {
          const sorted = g.c0 <= range.c1 && g.c1 >= range.c0
          let any = false
          for (let r = Math.max(g.r0, range.r0); sorted && !any && r <= Math.min(g.r1, range.r1); r++) any = moves(r)
          const cells = any ? cellsOf(g) : undefined
          if (!cells) return [g]
          moved = true
          return cells.map((x) => (x.c0 >= range.c0 && x.c0 <= range.c1 && moves(x.r0) ? { ...x, r0: range.r0 + to[x.r0 - range.r0], r1: range.r0 + to[x.r0 - range.r0] } : x))
        })
        return moved ? next!.map((g) => as(home, areaText(g), (f) => f)) : [as(home, areas, (f) => f)]
      }
      return same
    }
  }
}

/** several shifts and renames as one change, in the order they were made (`own` tracks the name of the holding sheet) */
function composed(list: { t: Transform; own: boolean }[], name: string): { rw: Rewrite; home: string } {
  const steps: { rw: Rewrite; home: string }[] = []
  let home = name
  for (const { t, own } of list) {
    steps.push({ rw: rewriteFor(t), home })
    if (own && t.kind === 'rename') home = t.to
  }
  const rw: Rewrite = {
    formula: (text) => steps.reduce((f, s) => s.rw.formula(f, s.home), text),
    name: (text) => steps.reduce((f, s) => s.rw.name(f), text),
    place: (areas, _home, _kind, _leaves, _safe, byCorner) => {
      let a = areas
      const formulas: Piece['formula'][] = []
      for (const s of steps) {
        const p = s.rw.place(a, s.home, 'block', false, false, byCorner)
        if (!p.length) return []
        a = p[0].areas
        formulas.push(p[0].formula)
      }
      // (each step on its own, in turn: what a conditional format's formulas are written for may change at any of them)
      return [as(name, a, (f) => formulas.reduce((x, step) => step(x), f))]
    },
    location: (text) => rw.formula(text, name),
    brk: (id, axis) => steps.reduce((x, s) => s.rw.brk(x, axis, s.home), id),
    source: (sheet, ref) => steps.reduce((x, s) => s.rw.source(x.sheet, x.ref), { sheet, ref }),
  }
  return { rw, home: name }
}

/** the formulas of piece `p` as they read from the first cell `first` instead of its own */
export const anchoredAt = (p: Piece, first: Range | undefined) => (text: string) => (p.first && first ? translateFormula(p.formula(text), first.r0 - p.first.r0, first.c0 - p.first.c0) : p.formula(text))

const clone = (n: RNode): RNode => ({ ...n, c: n.c.map((k) => (isNode(k) ? clone(k) : k)) })

/** whether an element of a sheet can go to another one: a link, and a conditional format that says nothing in extensions */
const canLeave = (n: RNode) => (local(n.q) === 'hyperlink' || (local(n.q) === 'conditionalFormatting' && getAttr(n, 'sqref') !== undefined && !serialize([n]).includes('extLst')))

/** the formulas an element holds, and the values of its thresholds */
function formulasOf(n: RNode, out: string[] = []): string[] {
  const name = local(n.q)
  if (name === 'cfvo') out.push(getAttr(n, 'val') ?? '')
  if (FORMULAS.has(name) && !n.c.some(isNode)) out.push(textContent(n))
  else for (const k of n.c) if (isNode(k)) formulasOf(k, out)
  return out
}

/**
 * Elements of a sheet (called `home`), as `rw` moves what they say. `left`: gets those that went to another sheet
 * (with the sheet), taken out of what is returned.
 */
export function followNodes(nodes: RChild[], rw: Rewrite, home: string, left?: { sheet: string; node: RNode }[]): RChild[] {
  const walk = (list: RChild[], formula: (text: string) => string, out: RChild[] = []): RChild[] => {
    for (const n of list) {
      if (!isNode(n)) {
        out.push(n)
        continue
      }
      const name = local(n.q)
      const attr = REF_ATTR[name]
      // x14 (extension list): the cells are an element, `<xm:sqref>`, not an attribute; with its cells gone the element is
      const sq = n.c.find((k): k is RNode => isNode(k) && local(k.q) === 'sqref')
      const areas = sq ? textContent(sq) : attr ? getAttr(n, attr) : undefined
      if (areas === undefined) {
        content(n, formula, out)
        continue
      }
      const told = rw.told?.(serialize([n]))
      if (told) {
        out.push(...told.map(nodeOf))
        continue
      }
      const kind = HOLDERS[name] ?? 'block'
      const byCorner = name === 'conditionalFormatting'
      let pieces = rw.place(areas, home, kind, !!left && canLeave(n), false, byCorner)
      const made: { sheet: string; node: RNode; areas: string; first?: Range; renew?: Piece['renew'] }[] = []
      if (kind === 'rule' && pieces.some((p) => p.first)) {
        const texts = formulasOf(n)
        if (pieces.some((p) => texts.some((f) => lost(f, p.formula(f))))) pieces = rw.place(areas, home, kind, !!left && canLeave(n), true, byCorner)
      }
      const worked = (formula: (text: string) => string) => {
        const node = pieces.length > 1 ? clone(n) : n
        const kept: RChild[] = []
        content(node, formula, kept)
        return kept.length ? node : undefined
      }
      for (const p of pieces) {
        // (two pieces whose formulas read the same from one first cell are one element over both: a colour scale stays
        // one scale. Only an element that may be on a list of ranges: a link is on one.)
        const like = (kind === 'rule' || name === 'ignoredError') && made.find((x) => x.sheet === p.sheet)
        if (like) {
          const node = worked(anchoredAt(p, like.first))
          if (node && serialize([node]) === serialize([like.node])) {
            like.areas += ' ' + p.areas
            continue
          }
        }
        const node = worked(p.formula)
        if (node) made.push({ sheet: p.sheet, node, areas: p.areas, first: p.first, renew: p.renew })
      }
      for (const [k, x] of made.entries()) {
        // (an id of a link split is one element's)
        if (k && name === 'hyperlink') x.node.a = x.node.a.replace(/\sxr:uid\s*=\s*("[^"]*"|'[^']*')/, '')
        // (two elements of one rule now: they must not be known by one name)
        if (x.renew && made.length > 1) rename(x.node, x.renew)
        if (x.areas !== areas) {
          const k = x.node.c.find((k): k is RNode => isNode(k) && local(k.q) === 'sqref')
          if (k) k.c = [escText(x.areas)]
          else setAttr(x.node, attr, x.areas)
        }
        if (x.sheet === home) out.push(x.node)
        else left!.push({ sheet: x.sheet, node: x.node })
      }
    }
    return out
  }
  /** the names (`id`, `xr:uid`, the `<x14:id>` that pairs a rule with its extension) an element and what it holds go by */
  const rename = (n: RNode, renew: (id: string) => string) => {
    const name = local(n.q)
    // (not `r:id` of a link: that names a relationship)
    if (name !== 'hyperlink') n.a = n.a.replace(/(\s(?:xr:uid|id)\s*=\s*)"(\{[^"]*\})"/g, (_, pre: string, id: string) => `${pre}"${renew(id)}"`)
    if (name === 'id' && n.c.length && !n.c.some(isNode)) n.c = [escText(renew(textContent(n)))]
    for (const k of n.c) if (isNode(k)) rename(k, renew)
  }
  /** what an element says besides its cells */
  const content = (n: RNode, formula: (text: string) => string, out: RChild[]) => {
    const name = local(n.q)
    if (name === 'hyperlink') {
      // a link to a place in the workbook names its sheet
      const to = getAttr(n, 'location')
      if (to !== undefined) {
        const next = rw.location(to, home, getAttr(n, 'id', true) !== undefined)
        if (next === null) return
        if (next !== to) setAttr(n, 'location', next)
      }
    }
    // a value of a conditional format, which may name a cell whatever its type (`<cfvo type="num" val="$A$1"/>`)
    if (name === 'cfvo') {
      const val = getAttr(n, 'val')
      const next = val === undefined ? undefined : formula(val)
      if (next !== undefined && next !== val) setAttr(n, 'val', next)
    }
    if (FORMULAS.has(name) && n.c.length && !n.c.some(isNode)) {
      const text = textContent(n)
      const next = formula(text)
      if (next !== text) n.c = [escText(next)]
    } else {
      const held = n.c.some(isNode)
      n.c = walk(n.c, formula)
      // an extension (or the list of them) whose content all went with its cells
      if (held && (name === 'ext' || name === 'extLst') && !n.c.some(isNode)) return
      // a group of sparklines without one
      if (name === 'sparklineGroup' && !kidOf(n, 'sparklines')) return
    }
    // where a form control or an embedded object stands on the sheet (`<anchor>` of its `<controlPr>` / `<objectPr>`)
    if (name === 'anchor') {
      for (const corner of [kidOf(n, 'from'), kidOf(n, 'to')]) {
        for (const axis of ['row', 'col'] as const) {
          const at = kidOf(corner, axis)
          if (!at) continue
          const was = textContent(at)
          const next = String(rw.brk(Number(was), axis, home))
          if (next !== was.trim()) at.c = [escText(next)]
        }
      }
    }
    if (name === 'rowBreaks' || name === 'colBreaks') {
      // a page break is above a row / left of a column (`id`, 0-based): it goes with it, or to the one that takes its place
      const axis = name === 'rowBreaks' ? 'row' : 'col'
      for (const b of kidsOf(n, 'brk')) {
        const id = Number(getAttr(b, 'id'))
        if (Number.isInteger(id)) setAttr(b, 'id', String(rw.brk(id, axis, home)))
      }
      if (getAttr(n, 'manualBreakCount') !== undefined) setAttr(n, 'manualBreakCount', String(kidsOf(n, 'brk').length))
    }
    if (name in LISTS || name === 'sortState') {
      const kids = kidsOf(n)
      if (name !== 'sortState' && !kids.length) return
      const count = LISTS[name]
      if (count && getAttr(n, count) !== undefined) setAttr(n, count, String(kids.length))
    }
    out.push(n)
  }
  return walk(nodes, (text) => rw.formula(text, home))
}

// ---------------------------------------------------------------- what follows the rows of a sheet, over the changes made

/**
 * A change made to the workbook that the sheets' XML follows when written (`followTail`), in the order made. Rows /
 * columns moved and sheets renamed are done then. What a move of a range, a sort or a deleted sheet changes is worked
 * out when the change is made and kept as the elements it changed (`SectionEdit`): two changes of other elements give
 * the same sheet in either order, and a copy that takes one back can, whether or not it made it itself.
 */
export type RefChange =
  | { kind: 'shift'; path: string; sheet: string; shift: Shift }
  | { kind: 'rename'; path: string; from: string; to: string }
  | { kind: 'sections'; edits: SectionEdit[] }

/**
 * The entries of section `name` (the links of `<hyperlinks>`, each `<conditionalFormatting>`…) of the sheet at `path`
 * that a change changed: each as it was and what it became (none: it went). `['', …]`: entries that came, put at place
 * `at` among them (-1: after the others).
 */
export interface SectionEdit {
  path: string
  name: string
  /** the namespace prefix of the sheet's elements, for a holding element that has to be made */
  prefix: string
  changes: [at: number, prev: string, next: string[]][]
  /** the attributes of the element holding the entries (a namespace they are written with may be declared there) */
  holder?: string
}

/**
 * `list` with `changes` made: an entry that reads as a change's `prev` (by `key`) gives way to what it became, one that
 * is not there any more is passed over. `made`: an entry from its text.
 */
function changed<T>(list: T[], changes: SectionEdit['changes'], key: (x: T) => string, made: (xml: string) => T): T[] {
  const at = new Map<string, number[]>()
  list.forEach((x, i) => {
    const k = key(x)
    const found = at.get(k)
    if (found) found.push(i)
    else at.set(k, [i])
  })
  // (the places of each: taken from the first on)
  for (const found of at.values()) found.reverse()
  const became = new Map<number, T[]>()
  const came = new Map<number, T[]>()
  for (const [place, prev, next] of changes) {
    if (prev === '') {
      const to = place < 0 || place > list.length ? list.length : place
      came.set(to, [...(came.get(to) ?? []), ...next.map(made)])
      continue
    }
    const i = at.get(key(made(prev)))?.pop()
    if (i !== undefined) became.set(i, next.map(made))
  }
  const out: T[] = []
  for (let i = 0; i <= list.length; i++) {
    for (const x of came.get(i) ?? []) out.push(x)
    if (i < list.length) for (const x of became.get(i) ?? [list[i]]) out.push(x)
  }
  return out
}

/** an entry in the list `changedAll` works on: the one before it and after it */
interface Link<T> {
  x: T
  prev?: Link<T>
  next?: Link<T>
  gone?: boolean
}

/**
 * `changed` for several sets of changes, one after the other, at the cost of the list once and of each change once: the
 * cost of following a sheet does not grow with the list times the changes made to it before. `keyOf`: the key of the
 * entry a change says was there.
 */
function changedAll<T>(list: T[], sets: SectionEdit['changes'][], key: (x: T) => string, made: (xml: string) => T, keyOf: (prev: string) => string): T[] {
  if (sets.length < 2) return sets.length ? changed(list, sets[0], key, made) : list
  let head: Link<T> = { x: list[0] }
  let tail = head
  let index = new Map<string, { at: number; found: Link<T>[] }>()
  const known = (link: Link<T>) => {
    const k = key(link.x)
    const q = index.get(k)
    if (q) q.found.push(link)
    else index.set(k, { at: 0, found: [link] })
  }
  /** `x` before `before` (none: at the end) */
  const insert = (x: T, before?: Link<T>) => {
    const after = before ? before.prev! : tail
    const link: Link<T> = { x, prev: after, next: before }
    after.next = link
    if (before) before.prev = link
    else tail = link
    known(link)
  }
  // (`head` holds no entry: the list starts after it)
  const load = (items: T[]) => {
    head.next = undefined
    tail = head
    index = new Map()
    for (const x of items) insert(x)
  }
  const items = () => {
    const out: T[] = []
    for (let l = head.next; l; l = l.next) out.push(l.x)
    return out
  }
  load(list)
  for (const set of sets) {
    // (entries put back at their places: counted in the list as it is)
    if (set.some(([at, prev]) => prev === '' && at >= 0)) {
      load(changed(items(), set, key, made))
      continue
    }
    // every one is found before any is changed: a change does not match what another of the same set made
    const found = set.map(([, prev]) => {
      if (prev === '') return undefined
      const q = index.get(keyOf(prev))
      while (q && q.at < q.found.length && q.found[q.at].gone) q.at++
      return q?.found[q.at++]
    })
    set.forEach(([, prev, next], i) => {
      const link = found[i]
      if (prev === '') for (const xml of next) insert(made(xml))
      else if (link) {
        for (const xml of next) insert(made(xml), link)
        link.gone = true
        link.prev!.next = link.next
        if (link.next) link.next.prev = link.prev
        else tail = link.prev!
      }
    })
  }
  return items()
}

/** what takes `changes` back */
function inverted(changes: SectionEdit['changes']): SectionEdit['changes'] {
  return changes.flatMap(([at, prev, next]): SectionEdit['changes'] => {
    if (prev === '') return next.map((x) => [at, x, []])
    if (!next.length) return [[at, '', [prev]]]
    return next.map((x, i) => [at, x, i ? [] : [prev]])
  })
}

/** the sections a move, a sort or a deleted sheet changes (`dataValidations` is the model's) */
const SECTIONS = ['protectedRanges', 'conditionalFormatting', 'hyperlinks', 'cellWatches', 'ignoredErrors', 'extLst']
/** the elements after `<sheetData>`, in the order of the schema */
const TAIL_ORDER = (
  'sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting ' +
  'dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing ' +
  'legacyDrawing legacyDrawingHF picture oleObjects controls webPublishItems tableParts extLst'
).split(' ')

/** sections whose entries are the elements of one that holds them; `extLst` is one entry, a `conditionalFormatting` one each */
const HELD = new Set(['protectedRanges', 'hyperlinks', 'cellWatches', 'ignoredErrors', 'tableParts'])

const named = (name: string) => (n: RChild): n is RNode => isNode(n) && local(n.q) === name

/** the entries of section `name` among `nodes` */
const entriesOf = (nodes: RChild[], name: string): RNode[] => (HELD.has(name) ? nodes.filter(named(name)).flatMap((n) => n.c.filter(isNode)) : nodes.filter(named(name)))

/** `nodes` with `entries` as the section `name`, where it is or where the schema has it (`prefix`: of an element made for them) */
function setSection(nodes: RChild[], name: string, entries: RNode[], prefix: string, attrs?: string): RChild[] {
  const at = nodes.findIndex(named(name))
  const rest = nodes.filter((n) => !named(name)(n))
  let to = at
  if (to < 0) {
    const rank = TAIL_ORDER.indexOf(name)
    to = rest.findIndex((n) => isNode(n) && TAIL_ORDER.indexOf(local(n.q)) > rank)
    if (to < 0) to = rest.length
  }
  let put = entries
  if (HELD.has(name) && entries.length) {
    let holder = at >= 0 ? (nodes[at] as RNode) : undefined
    if (!holder) {
      holder = el(prefix + name, {})
      if (attrs) holder.a = attrs
    }
    holder.c = entries
    holder.self = false
    if (getAttr(holder, 'count') !== undefined) setAttr(holder, 'count', String(entries.length))
    put = [holder]
  }
  rest.splice(to, 0, ...put)
  return rest
}

const nodeOf = (xml: string) => parseRaw(xml).find(isNode)!

/** the changes `log` as they are for the sheet at `path`, called `name` now: what it was called then, and each step */
export function tailSteps(log: RefChange[], path: string, name: string): { run: { t: Transform; own: boolean }[]; home: string; edits: SectionEdit[] }[] {
  let home = log.find((c): c is Extract<RefChange, { kind: 'rename' }> => c.kind === 'rename' && c.path === path)?.from ?? name
  const out: { run: { t: Transform; own: boolean }[]; home: string; edits: SectionEdit[] }[] = []
  let run: { t: Transform; own: boolean }[] = []
  let was = home
  const flush = (edits: SectionEdit[]) => {
    if (run.length || edits.length) out.push({ run, home: was, edits })
    run = []
    was = home
  }
  for (const c of log) {
    if (c.kind === 'sections') {
      const edits = c.edits.filter((e) => e.path === path)
      if (edits.length) flush(edits)
      continue
    }
    const own = c.path === path
    run.push({ t: c.kind === 'shift' ? { kind: 'shift', sheet: c.sheet, shift: c.shift } : { kind: 'rename', from: c.from, to: c.to }, own })
    if (own && c.kind === 'rename') home = c.to
  }
  flush([])
  return out
}

/** what follows `</sheetData>` (without `</worksheet>`), parsed, after the changes of `log` */
function replay(nodes: RChild[], log: RefChange[], path: string, name: string): RChild[] {
  // (the edits of a section, made one after the other with no rows moved between them, are made in one go)
  const waiting = new Map<string, SectionEdit[]>()
  const flush = () => {
    for (const [section, edits] of waiting) {
      const list = changedAll(entriesOf(nodes, section), edits.map((e) => e.changes), (n) => serialize([n]), nodeOf, (prev) => prev)
      nodes = setSection(nodes, section, list, edits[0].prefix, edits.find((e) => e.holder !== undefined)?.holder)
    }
    waiting.clear()
  }
  for (const step of tailSteps(log, path, name)) {
    if (step.run.length) {
      flush()
      const { rw } = composed(step.run, step.home)
      nodes = followNodes(nodes, rw, step.home)
    }
    for (const e of step.edits) {
      const had = waiting.get(e.name)
      if (had) had.push(e)
      else waiting.set(e.name, [e])
    }
  }
  flush()
  return nodes
}

/**
 * The places in the workbook a sheet's links name by a relationship (`Target="#Other!A1"`, what openpyxl writes for
 * `cell.hyperlink = "#Other!A1"`), by its id: a link with one is read as one with that `location`.
 */
export function placeRels(rels: Map<string, Rel> | undefined): Map<string, string> {
  const out = new Map<string, string>()
  for (const r of rels?.values() ?? []) {
    if (!r.external || !/^\s*#\s*\S/.test(r.target)) continue
    const text = r.target.trim().slice(1)
    let place = text
    try {
      // (a target is an address: some write the space of a sheet's name as `%20`)
      place = decodeURIComponent(text)
    } catch {
      // (a `%` of the name itself)
    }
    out.set(r.id, /[\0-\x1f]/.test(place) ? text : place)
  }
  return out
}

/** `xml` with the links whose relationship is one of `places` saying the place themselves */
export function withPlaces(xml: string, places: Map<string, string>): string {
  if (!places.size) return xml
  return xml.replace(/<(?:[\w.-]+:)?hyperlink\b(?:[^>"']|"[^"]*"|'[^']*')*>/g, (el) => {
    const m = /\s[\w.-]+:id\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(el)
    const place = m ? places.get(decodeEntities(m[1] ?? m[2])) : undefined
    if (!m || place === undefined) return el
    // (one that says a place beside it goes to that)
    if (/\slocation\s*=\s*(?:"[^"]|'[^'])/.test(el)) return el.replace(m[0], '')
    return el.replace(/\slocation\s*=\s*(?:""|'')/, '').replace(m[0], () => ` location="${escAttr(place)}"`)
  })
}

/**
 * What follows `</sheetData>` in the sheet at `path` (called `name` now), after the changes of `log`; `places`: see
 * `placeRels`.
 */
export function followTail(xml: string, log: RefChange[], path: string, name: string, places: Map<string, string>): string {
  // (changes of other sheets' sections say nothing here: the text is written as it is, unparsed)
  if (!tailSteps(log, path, name).length) return xml
  xml = withPlaces(xml, places)
  // the tail ends with the tag that closes the sheet: not part of what is parsed
  const end = xml.lastIndexOf('</')
  if (end < 0) return xml
  let nodes: RChild[]
  try {
    nodes = parseRaw(xml.slice(0, end))
  } catch {
    return xml
  }
  return serialize(replay(nodes, log, path, name)) + xml.slice(end)
}

/** elements that follow the rows of the sheet at `path` that no move, sort or deletion reads: the model's lists (`followNodes` for them) */
export function followRest(nodes: RChild[], log: RefChange[], path: string, name: string): RChild[] {
  return replay(nodes, log.filter((c) => c.kind !== 'sections'), path, name)
}

/** a link of a sheet as its file or the changes made since give it */
export interface LinkAt {
  ref: string
  rid?: string
  location?: string
  tooltip?: string
}

/** the links of the file of the sheet at `path` (called `name` now) after the changes of `log` */
export function linksAfter(links: LinkAt[], log: RefChange[], path: string, name: string): LinkAt[] {
  const key = (l: LinkAt) => JSON.stringify([l.ref, l.rid ?? '', l.location ?? '', l.tooltip ?? ''])
  const made = (xml: string): LinkAt => {
    const n = nodeOf(xml)
    return { ref: getAttr(n, 'ref') ?? '', rid: getAttr(n, 'id', true) || undefined, location: getAttr(n, 'location') || undefined, tooltip: getAttr(n, 'tooltip') || undefined }
  }
  let waiting: SectionEdit['changes'][] = []
  const flush = () => {
    links = changedAll(links, waiting, key, made, (prev) => key(made(prev)))
    waiting = []
  }
  for (const step of tailSteps(log, path, name)) {
    if (step.run.length) {
      flush()
      const { rw } = composed(step.run, step.home)
      links = links.flatMap((l) => {
        const [p] = rw.place(l.ref, step.home, 'link', false)
        if (!p) return []
        const location = l.location === undefined ? undefined : rw.location(l.location, step.home, !!l.rid)
        return location === null ? [] : [p.areas === l.ref && location === l.location ? l : { ...l, ref: p.areas, location }]
      })
    }
    for (const e of step.edits) if (e.name === 'hyperlinks') waiting.push(e.changes)
  }
  flush()
  return links
}

/**
 * The cells the elements of a sheet are on, and those their formulas and locations name (`on`: the sheet, when they
 * say one). More than there are is no harm (it is asked whether a sheet needs to be looked at), fewer is.
 */
interface Named {
  /** each once, by what it says: an element written again and again adds nothing */
  on: Map<string, Range>
  refs: Map<string, { sheet?: string; g: Range }>
}

const addOn = (into: Named, g: Range) => into.on.set(`${g.r0},${g.c0},${g.r1},${g.c1}`, g)
const addRef = (into: Named, sheet: string | undefined, g: Range) => into.refs.set(`${sheet}!${g.r0},${g.c0},${g.r1},${g.c1}`, { sheet, g })

/** what the text of a sheet's elements names (`Named`), added to `into`: read without parsing it */
function scan(xml: string, into: Named = { on: new Map(), refs: new Map() }): Named {
  const areas = (text: string) => {
    for (const part of text.trim().split(/\s+/)) for (const g of areasOf(part) ?? []) addOn(into, g)
  }
  const formula = (text: string) => {
    for (const a of refsIn(textContent(text))) if (a.kind === 'cell' || a.kind === 'area') addRef(into, a.sheet, { r0: a.r0, c0: a.c0, r1: a.r1, c1: a.c1 })
  }
  for (const m of xml.matchAll(/\s(ref|sqref|r|location|val)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
    const value = m[2] ?? m[3]
    if (m[1] === 'location' || m[1] === 'val') formula(value)
    else areas(value)
  }
  for (const m of xml.matchAll(/<(?:[\w.-]+:)?(sqref|formula|formula1|formula2|f)(?:\s[^>]*)?>([^<]+)</g)) {
    if (m[1] === 'sqref') areas(m[2])
    else formula(m[2])
  }
  return into
}

const some = <T,>(all: Map<string, T>, is: (x: T) => boolean) => {
  for (const x of all.values()) if (is(x)) return true
  return false
}

/** `named` after rows / columns moved or a sheet was renamed (`home`: the sheet the elements are on) */
function carried(named: Named, c: Extract<RefChange, { kind: 'shift' | 'rename' }>, own: boolean, home: string): Named {
  const out: Named = { on: new Map(), refs: new Map() }
  if (c.kind === 'rename') {
    out.on = named.on
    for (const x of named.refs.values()) addRef(out, x.sheet !== undefined && sameName(x.sheet, c.from) ? c.to : x.sheet, x.g)
    return out
  }
  const move = (g: Range): Range | undefined => {
    const rows = c.shift.axis === 'row' ? shiftSpan(g.r0, g.r1, c.shift, lastOf(c.shift)) : ([g.r0, g.r1] as [number, number])
    const cols = c.shift.axis === 'col' ? shiftSpan(g.c0, g.c1, c.shift, lastOf(c.shift)) : ([g.c0, g.c1] as [number, number])
    return rows && cols ? { r0: rows[0], c0: cols[0], r1: rows[1], c1: cols[1] } : undefined
  }
  if (own) for (const g of named.on.values()) {
    const next = move(g)
    if (next) addOn(out, next)
  }
  else out.on = named.on
  for (const x of named.refs.values()) {
    const next = sameName(x.sheet ?? home, c.sheet) ? move(x.g) : x.g
    if (next) addRef(out, x.sheet, next)
  }
  return out
}

/** what each sheet names, as far as the changes were taken in (`TailOf.memo`) */
const namedAt = new WeakMap<object, { log: RefChange[]; home: string; named: Named }>()

/** what the elements of `s` name now: read from the file's text once, then from what each change brought */
function namedBy(s: TailOf): Named {
  let had = namedAt.get(s.memo)
  if (!had || had.log.some((c, i) => s.log[i] !== c)) {
    const home = s.log.find((c): c is Extract<RefChange, { kind: 'rename' }> => c.kind === 'rename' && c.path === s.path)?.from ?? s.name
    had = { log: [], home, named: scan(s.tail) }
  }
  let { home, named } = had
  for (const c of s.log.slice(had.log.length)) {
    if (c.kind === 'sections') {
      for (const e of c.edits) if (e.path === s.path) for (const [, , next] of e.changes) for (const xml of next) scan(xml, named)
      continue
    }
    const own = c.path === s.path
    named = carried(named, c, own, home)
    if (own && c.kind === 'rename') home = c.to
  }
  namedAt.set(s.memo, { log: [...s.log], home, named })
  return named
}

/**
 * Whether a move or a sort can change elements of the sheet called `sheet` that name `named`: they are on cells that
 * move or are written over, or a formula of theirs names cells that move. (Most sheets and most elements, after most
 * changes, do not: nothing of them is read or written then.)
 */
function concerns(named: Named, sheet: string, t: Transform): boolean {
  if (t.kind === 'sort') return sameName(sheet, t.sheet) && some(named.on, (g) => meets(g, t.range))
  if (t.kind !== 'move') return true
  const m = t.move
  const from: Range = { r0: m.r0, c0: m.c0, r1: m.r1, c1: m.c1 }
  const to: Range = { r0: m.r0 + m.dr, c0: m.c0 + m.dc, r1: m.r1 + m.dr, c1: m.c1 + m.dc }
  return (
    (sameName(sheet, m.from) && some(named.on, (g) => meets(g, from))) ||
    (sameName(sheet, m.to) && some(named.on, (g) => meets(g, to))) ||
    some(named.refs, (x) => sameName(x.sheet ?? sheet, m.from) && meets(x.g, from))
  )
}

/** a sheet as `followChange` needs it */
export interface TailOf {
  path: string
  name: string
  /** what follows its rows, as the file (or the XML it was made with) has it */
  tail: string
  /** the changes made since that XML was (`RefChange`) */
  log: RefChange[]
  /** the same object for the same text each time it is asked about: what was read of it is kept by it */
  memo: object
}

const nameIn = (text: string, name: string) => text.includes(name.toLowerCase()) || text.includes(escText(name).toLowerCase()) || text.includes(name.replace(/'/g, "''").toLowerCase())

const MAIN_NS = new Set(['http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'http://purl.oclc.org/ooxml/spreadsheetml/main'])
const REL_NS = new Set(['http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'http://purl.oclc.org/ooxml/officeDocument/relationships'])

/** namespaces by the prefix they are declared with ('': the default one) */
export type Namespaces = Map<string, string>

const attributes = (a: string) => [...a.matchAll(/([^\s=]+)\s*=\s*("[^"]*"|'[^']*')/g)].map((m) => ({ name: m[1], value: m[2] }))

/** the namespaces the attribute text of an element declares, added to those in force around it */
export function declared(a: string, around: Namespaces = new Map()): Namespaces {
  const out = new Map(around)
  for (const x of attributes(a)) if (x.name === 'xmlns' || x.name.startsWith('xmlns:')) out.set(x.name.slice(6), textContent(x.value.slice(1, -1)))
  return out
}

/**
 * An element taken from one sheet to another, written for where it goes: a name is known by its namespace, not by the
 * prefix it had. `around`: the namespaces in force where it was; `root`: those of the sheet it goes to, `P` the prefix
 * of that sheet's elements. What the new place does not declare is declared on the element. Attributes of extensions
 * (which the sheet it was on may tell readers to pass over) are left behind. Returns the attribute naming its
 * relationship, when it has one, and the element it is on.
 */
function transplant(node: RNode, around: Namespaces, root: Namespaces, P: string): { at: RNode; name: string } | undefined {
  const need = new Map<string, string>()
  let rel: { at: RNode; name: string } | undefined
  const declare = (prefix: string, uri: string) => {
    if (root.get(prefix) !== uri) need.set(prefix, uri)
  }
  const walk = (n: RNode, around: Namespaces) => {
    const env = declared(n.a, around)
    const colon = n.q.indexOf(':')
    const prefix = colon < 0 ? '' : n.q.slice(0, colon)
    const uri = env.get(prefix)
    const foreign = uri !== undefined && !MAIN_NS.has(uri)
    if (foreign) declare(prefix, uri)
    else n.q = P + local(n.q)
    let a = ''
    for (const x of attributes(n.a)) {
      if (x.name === 'xmlns' || x.name.startsWith('xmlns:')) continue
      let name = x.name
      const at = name.indexOf(':')
      if (at >= 0 && name.slice(0, at) !== 'xml') {
        const space = env.get(name.slice(0, at))
        if (space === undefined) continue
        if (REL_NS.has(space)) {
          // (the sheet's own prefix for it; else `r`, which is what every reader knows, declared here)
          const as = [...root].find(([p, u]) => p && u === space)?.[0] ?? 'r'
          declare(as, space)
          name = as + name.slice(at)
          rel = { at: n, name }
        } else if (foreign) declare(name.slice(0, at), space)
        else continue
      }
      a += ` ${name}=${x.value}`
    }
    n.a = a
    for (const k of n.c) if (isNode(k)) walk(k, env)
  }
  walk(node, around)
  for (const [prefix, uri] of need) node.a += ` xmlns${prefix ? ':' + prefix : ''}="${escAttr(uri)}"`
  return rel
}

/** the priorities of the rules of conditional formats among `entries` */
const priorities = (entries: RNode[]) => entries.flatMap((n) => [...serialize([n]).matchAll(/\spriority\s*=\s*["'](\d+)["']/g)].map((m) => Number(m[1])))

/** what follows the rows of each sheet as last worked out (by `TailOf.memo`), and the changes taken into it */
const tails = new WeakMap<object, { log: RefChange[]; nodes: RChild[] }>()

/**
 * What follows the rows of `s` now, parsed: from what was last worked out and the changes made since, when those before
 * are still made (else from the text), so that a change costs no more for the changes made before it. Not to be changed.
 */
export function tailNow(s: TailOf): RChild[] | undefined {
  let had = tails.get(s.memo)
  if (had && had.log.some((c, i) => s.log[i] !== c)) had = undefined
  try {
    const end = s.tail.lastIndexOf('</')
    if (!had && end < 0) return undefined
    const nodes = replay(had ? had.nodes : parseRaw(s.tail.slice(0, end)), had ? s.log.slice(had.log.length) : s.log, s.path, s.name)
    tails.set(s.memo, { log: [...s.log], nodes })
    return nodes
  } catch {
    tails.delete(s.memo)
    return undefined
  }
}

/** the elements of `nodes` that say which cells they are on, each as it is written */
function placedIn(nodes: RChild[], out: string[] = []): string[] {
  for (const n of nodes) {
    if (!isNode(n)) continue
    const attr = REF_ATTR[local(n.q)]
    if ((attr && getAttr(n, attr) !== undefined) || n.c.some((k) => isNode(k) && local(k.q) === 'sqref')) out.push(serialize([n]))
    else placedIn(n.c, out)
  }
  return out
}

/**
 * What the elements of a sheet become when the sort that made the changes `made` is taken back (`which` 'next': made
 * again): by the text of each that reads as the sort left it (`Rewrite.told`). An entry may hold several (`extLst`):
 * each is on its own. One split by the sort (a link) comes back when all its parts are there. `stays`: told of one the
 * sort left where it was.
 */
function toldBy({ edits, which }: Made, nodes: RChild[], stays: () => void): NonNullable<Rewrite['told']> {
  const there = new Map<string, number>()
  for (const name of SECTIONS) for (const x of placedIn(entriesOf(nodes, name))) there.set(x, (there.get(x) ?? 0) + 1)
  const becomes = new Map<string, string[][]>()
  const pair = (was: string[], next: string[]) => {
    const [from, to] = which === 'prev' ? [next, was] : [was, next]
    if (from.some((x) => !there.get(x))) return
    from.forEach((x, i) => {
      there.set(x, there.get(x)! - 1)
      becomes.set(x, [...(becomes.get(x) ?? []), i ? [] : to])
    })
  }
  for (const e of edits) for (const [, was, next] of e.changes) {
    const [before, after] = [placedIn(parseRaw(was)), placedIn(next.flatMap((x) => parseRaw(x)))]
    if (before.length === 1 || after.length === 1) pair(before, after)
    else if (before.length === after.length) before.forEach((x, i) => pair([x], [after[i]]))
  }
  return (xml) => {
    const to = becomes.get(xml)?.shift()
    if (to?.[0] === xml) stays()
    return to
  }
}

/** a sort that is taken back (`prev`) or made again (`next`), by what it changed */
export interface Made {
  edits: SectionEdit[]
  which: 'prev' | 'next'
}

/**
 * What a move of a range, a sort or a deleted sheet changes in what follows the rows of the sheets: for each section
 * that changes, its text before and after. Elements that leave a sheet come to the one they went to (`relink` gives a
 * link with an address outside the file its relationship there; `rootOf`, the namespaces the root of a sheet declares).
 * `made`: the sort that `t` takes back or makes again: the elements that still read as it left them are as they were
 * before it, word for word. The others somebody changed since (another sort of cells they are on too), or put there:
 * they go with their cells, as the values do.
 */
export async function followChange(
  sheets: TailOf[],
  t: Transform,
  relink: (from: string, to: string, id: string) => Promise<string | undefined>,
  rootOf: (path: string) => Promise<Namespaces> = async () => new Map(),
  made?: Made,
): Promise<SectionEdit[]> {
  const rw = rewriteFor(t)
  const named = t.kind === 'move' ? t.move.from : t.kind === 'drop' ? t.sheet : t.kind === 'rename' ? t.from : undefined
  const edits: SectionEdit[] = []
  const arriving: { sheet: string; from: string; node: RNode; around: Namespaces }[] = []
  const prefixOfSheet = (s: TailOf) => prefixOf(/<\/((?:[\w.-]+:)?worksheet)\s*>\s*$/.exec(s.tail)?.[1] ?? '')
  const change = (s: TailOf, name: string, holder?: RNode): SectionEdit => {
    let e = edits.find((x) => x.path === s.path && x.name === name)
    if (!e) edits.push((e = { path: s.path, name, prefix: prefixOfSheet(s), changes: [], ...(holder?.a ? { holder: holder.a } : {}) }))
    return e
  }
  for (const s of sheets) {
    if (t.kind === 'move' || t.kind === 'sort') {
      if (!concerns(namedBy(s), s.name, t)) continue
    } else {
      // (a sheet that is not the one the change is made on nor names it says nothing about it)
      const low = s.tail.toLowerCase()
      const names = t.kind === 'columns' ? t.renames.map((x) => x.table) : named === undefined ? [] : [named]
      if (!(names.length && (names.some((n) => nameIn(low, n)) || s.log.some((c) => c.kind !== 'shift')))) continue
    }
    const nodes = tailNow(s)
    if (!nodes) continue
    if (made) rw.told = toldBy(made, nodes, () => (rw.stayed = true))
    for (const name of SECTIONS) {
      const holder = HELD.has(name) ? nodes.find((n): n is RNode => isNode(n) && local(n.q) === name) : undefined
      entriesOf(nodes, name).forEach((entry, i) => {
        const was = serialize([entry])
        if (!concerns(scan(was), s.name, t)) return
        const left: { sheet: string; node: RNode }[] = []
        rw.stayed = false
        const now = followNodes([clone(entry)], rw, s.name, left).map((n) => serialize([n]))
        if (now.length !== 1 || now[0] !== was || rw.stayed) change(s, name, holder).changes.push([i, was, now])
        for (const x of left) arriving.push({ sheet: x.sheet, from: s.path, node: x.node, around: declared(holder?.a ?? '') })
      })
    }
  }
  /** the priorities taken on a sheet that rules come to, after what the change did there */
  const taken = new Map<string, Set<number>>()
  for (const a of arriving) {
    const to = sheets.find((x) => sameName(x.name, a.sheet))
    if (!to) continue
    const node = a.node
    const around = new Map([...(await rootOf(a.from)), ...a.around])
    const rel = transplant(node, around, await rootOf(to.path), prefixOfSheet(to))
    const section = local(node.q) === 'hyperlink' ? 'hyperlinks' : 'conditionalFormatting'
    if (rel && section === 'hyperlinks') {
      const id = attributes(rel.at.a).find((x) => x.name === rel.name)!.value.slice(1, -1)
      const next = await relink(a.from, to.path, id)
      if (next === undefined) continue
      setAttr(rel.at, rel.name, next)
    }
    if (section === 'conditionalFormatting') {
      // two rules of a sheet do not have one priority: one that comes to a sheet where its own is taken goes after all
      let used = taken.get(to.path)
      if (!used) {
        const nodes = tailNow(to) ?? []
        const after = (name: string) => changed(entriesOf(nodes, name), edits.find((e) => e.path === to.path && e.name === name)?.changes.filter((c) => c[1] !== '') ?? [], (n) => serialize([n]), nodeOf)
        taken.set(to.path, (used = new Set([...priorities(after('conditionalFormatting')), ...priorities(after('extLst'))])))
      }
      for (const rule of kidsOf(node, 'cfRule')) {
        let priority = Number(getAttr(rule, 'priority'))
        if (!priority) continue
        if (used.has(priority)) setAttr(rule, 'priority', String((priority = Math.max(...used) + 1)))
        used.add(priority)
      }
    }
    change(to, section).changes.push([-1, '', [serialize([node])]])
  }
  return edits
}

/** what takes `edits` back (`which` 'prev') or makes them again */
export const turned = (edits: SectionEdit[], which: 'prev' | 'next'): SectionEdit[] => (which === 'next' ? edits : edits.map((e) => ({ ...e, changes: inverted(e.changes) })))

/** the sheet of `s` without the entries of `<tableParts>` that name the relationships `ids`: its tables are gone */
export function dropTableParts(s: TailOf, ids: Set<string>): SectionEdit[] {
  const nodes = tailNow(s)
  if (!nodes) return []
  const changes: SectionEdit['changes'] = []
  entriesOf(nodes, 'tableParts').forEach((n, i) => {
    if (ids.has(getAttr(n, 'id', true) ?? '')) changes.push([i, serialize([n]), []])
  })
  const holder = nodes.find((n): n is RNode => isNode(n) && local(n.q) === 'tableParts')
  const prefix = prefixOf(/<\/((?:[\w.-]+:)?worksheet)\s*>\s*$/.exec(s.tail)?.[1] ?? '')
  return changes.length ? [{ path: s.path, name: 'tableParts', prefix, changes, ...(holder?.a ? { holder: holder.a } : {}) }] : []
}

/** the conditional formats of the sheet of `s` with their cells (`sqref`) as `fn` says */
export function resizeRules(s: TailOf, fn: (sqref: string) => string): SectionEdit[] {
  const nodes = tailNow(s)
  if (!nodes) return []
  const changes: SectionEdit['changes'] = []
  entriesOf(nodes, 'conditionalFormatting').forEach((n, i) => {
    const sqref = getAttr(n, 'sqref')
    if (sqref === undefined || fn(sqref) === sqref) return
    const next = clone(n)
    setAttr(next, 'sqref', fn(sqref))
    changes.push([i, serialize([n]), [serialize([next])]])
  })
  const prefix = prefixOf(/<\/((?:[\w.-]+:)?worksheet)\s*>\s*$/.exec(s.tail)?.[1] ?? '')
  return changes.length ? [{ path: s.path, name: 'conditionalFormatting', prefix, changes }] : []
}

// ---------------------------------------------------------------- the other parts

/** rewrites the text of every `<c:f>` (the cells a chart draws) of a chart part */
const chartFormulas = (xml: string, fn: (f: string) => string) =>
  xml.replace(/(<(?:[\w.-]+:)?f>)([^<]*)(<\/(?:[\w.-]+:)?f>)/g, (all, open: string, text: string, close: string) => {
    const f = textContent(text)
    const g = fn(f)
    return g === f ? all : open + escText(g) + close
  })

const isChart = (path: string) => /^xl\/charts\/[^/]+\.xml$/i.test(path)
const isPivotCache = (path: string) => /^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/i.test(path)
const isCtrlProp = (path: string) => /^xl\/ctrlProps\/[^/]+\.xml$/i.test(path)
const isDrawing = (path: string) => /^xl\/drawings\/[^/]+\.xml$/i.test(path)
/** the older drawing of a sheet: the shapes of its notes, form controls and embedded objects */
const isVml = (path: string) => /^xl\/drawings\/[^/]+\.vml$/i.test(path)

/** the attributes of a form control (`<formControlPr>`) that name the cells it is linked to */
const CONTROL_LINKS = ['fmlaLink', 'fmlaRange', 'fmlaGroup', 'fmlaTxbx']

/** the attributes `attrs` of the elements `tag` (a regular expression source, without prefix) of `xml`, their values passed through `fn` */
function mapAttrs(xml: string, tag: string, attrs: string[], fn: (value: string) => string): string {
  const open = new RegExp(`<(?:[\\w.-]+:)?${tag}\\b(?:[^>"']|"[^"]*"|'[^']*')*>`, 'g')
  return xml.replace(open, (el) =>
    el.replace(new RegExp(`(\\s(?:${attrs.join('|')})=)(?:"([^"]*)"|'([^']*)')`, 'g'), (all, pre: string, a: string | undefined, b: string | undefined) => {
      const v = textContent(a ?? b ?? '')
      const w = fn(v)
      return w === v ? all : `${pre}"${escAttr(w)}"`
    }),
  )
}

/** the elements of a shape of a VML drawing (`<x:ClientData>`) that name the cells it is linked to */
const VML_LINKS = /(<((?:[\w.-]+:)?Fmla(?:Link|Range|Group|Txbx|Pict))>)([^<]*)(<\/\2>)/g

/** the cells a form control or a shape of a drawing is linked to, by `fn` */
const links = (fn: (f: string) => string) => (xml: string, path: string) =>
  isVml(path) ? xml.replace(VML_LINKS, (all, open: string, _name: string, text: string, close: string) => {
    const was = textContent(text)
    const next = fn(was)
    return next === was ? all : `${open}${escText(next)}${close}`
  })
  : isCtrlProp(path) ? mapAttrs(xml, 'formControlPr', CONTROL_LINKS, fn) : mapAttrs(xml, '(?:sp|graphicFrame|cxnSp)', ['textlink'], fn)

/** A pivot cache whose data is cells of a sheet: `<worksheetSource ref sheet>`, moved as `rw` moves them. */
function cacheSources(xml: string, rw: Rewrite): string {
  if (!xml.includes('worksheetSource')) return xml
  const nodes = parseRaw(xml)
  let changed = false
  const walk = (list: RChild[]) => {
    for (const n of list) {
      if (!isNode(n)) continue
      if (local(n.q) === 'worksheetSource') {
        const ref = getAttr(n, 'ref')
        const on = getAttr(n, 'sheet')
        if (on === undefined) continue
        const next = rw.source(on, ref ?? '')
        if (next.sheet !== on) {
          setAttr(n, 'sheet', next.sheet)
          changed = true
        }
        if (ref !== undefined && next.ref !== ref) {
          setAttr(n, 'ref', next.ref)
          changed = true
        }
      } else walk(n.c)
    }
  }
  walk(nodes)
  return changed ? serialize(nodes) : xml
}

/** the formulas of the columns of a table part (calculated, totals), by `formula` */
export function rewriteTable(xml: string, formula: (text: string) => string): string {
  return followTable(xml, undefined, formula, { parts: [], headers: [], gone: [], removed: [] })!
}

/**
 * The formulas of a drawing and what it shows, copied with their sheet: the cells its charts draw and the cells its
 * shapes are linked to, by `formula`. `names`: the defined names; a chart of the newer kind names its cells by hidden
 * ones, whose formulas the copy says itself. A pivot chart of a pivot table of the sheet is the copy's one.
 */
export async function rewriteDrawn(pkg: OpcPackage, parts: { path: string; type: string }[], formula: (text: string) => string, names: Map<string, string>, sheet: { from: string; to: string }): Promise<void> {
  const of = (test: (type: string) => boolean) => parts.filter((p) => test(p.type)).map((p) => p.path)
  const cells = (f: string) => {
    const named = /^_xlchart\./i.test(f) ? names.get(f.toLowerCase()) : undefined
    if (named === undefined) return formula(f)
    const next = formula(named)
    return next === named ? f : next
  }
  const pivot = (xml: string) =>
    xml.replace(/(<(?:[\w.-]+:)?pivotSource>\s*<(?:[\w.-]+:)?name>(?:\[\d+\])?)([^<]*)!/, (all, open: string, name: string) =>
      textContent(name).replace(/^'|'$/g, '').replace(/''/g, "'").toLowerCase() === sheet.from.toLowerCase() ? `${open}${escText(quoteSheet(sheet.to))}!` : all,
    )
  await editParts(pkg, of((t) => t === 'chart' || t === 'chartEx'), (xml) => pivot(chartFormulas(xml, cells)))
  await editParts(pkg, of((t) => t === 'drawing' || t === 'chartUserShapes'), links(formula))
}

/** `fn` over the text of each part of `paths` that the package has: the parts it changed */
async function editParts(pkg: OpcPackage, paths: Iterable<string>, fn: (xml: string, path: string) => string): Promise<PartEdit[]> {
  const out: PartEdit[] = []
  for (const path of new Set(paths)) {
    if (!pkg.has(path)) continue
    let prev: string
    try {
      prev = await pkg.text(path)
    } catch {
      continue
    }
    const next = fn(prev, path)
    if (next === prev) continue
    pkg.setPart(path, next)
    out.push({ path, prev, next })
  }
  return out
}

/** the defined names of the workbook part, each rewritten by `fn` */
function definedNames(xml: string, fn: (f: string) => string): string {
  if (!xml.includes('definedName')) return xml
  const nodes = parseRaw(xml)
  let changed = false
  for (const n of kidsOf(kidOf(rootEl(nodes), 'definedNames'), 'definedName')) {
    const f = textContent(n)
    const g = fn(f)
    if (g === f) continue
    n.c = [escText(g)]
    changed = true
  }
  return changed ? serialize(nodes) : xml
}

/** a header cell to write: a table got a column */
export interface NewHeader {
  r: number
  c: number
  text: string
}

/** what `followParts` did */
export interface FollowedParts {
  /** the parts rewritten (a part that went has no text after) */
  parts: PartEdit[]
  /** the header cells of the columns tables got (a table names each of its columns in its first row) */
  headers: NewHeader[]
  /** the columns and tables that are gone: what names them has to say so */
  gone: ColumnRename[]
  /** the relationships of the sheets that led to a table that is gone (their `<tablePart>` goes too) */
  removed: { path: string; id: string }[]
}

/** takes `paths` out of the package, with what only they held up: every part that changed for it, as it was and is */
async function dropParts(pkg: OpcPackage, paths: string[]): Promise<PartEdit[]> {
  const plan = await pkg.planRemoval(paths)
  const touched = [...plan.dropped, ...plan.dropped.map(relsPathFor), ...plan.referrers.map((r) => relsPathFor(r.part)), '[Content_Types].xml']
  const had = await Promise.all([...new Set(touched)].filter((p) => pkg.has(p)).map(async (path) => ({ path, prev: await pkg.text(path) })))
  await pkg.removeParts(paths)
  const out: PartEdit[] = []
  for (const { path, prev } of had) {
    const next = pkg.has(path) ? await pkg.text(path) : ''
    if (next !== prev) out.push({ path, prev, next })
  }
  return out
}

/** gives columns of the table of `part` their names: `names` by place, left to right */
export async function renameTableColumns(pkg: OpcPackage, part: string, names: Map<number, string>): Promise<PartEdit[]> {
  return editParts(pkg, [part], (xml) => {
    const nodes = parseRaw(xml)
    const cols = kidsOf(kidOf(rootEl(nodes), 'tableColumns'), 'tableColumn')
    for (const [i, name] of names) if (cols[i]) setAttr(cols[i], 'name', encodeColumn(name))
    return serialize(nodes)
  })
}

/**
 * The parts of the workbook besides the sheets, after `t`: the defined names (`mainPath` given; a renamed or deleted
 * sheet's are done with the list of sheets), the cells charts draw and pivot caches read, the cells form controls and
 * shapes are linked to (those of `own`, the sheets whose controls follow cells that move; every one of them for a sheet
 * renamed or deleted), and, for rows / columns inserted or deleted, the tables, pictures, charts and pivot tables of
 * the sheet itself, which are on cells (`own`). The formulas of the tables of every sheet of `book` follow as those of
 * cells do, and a table with none of its cells left is taken out of the package.
 */
export async function followParts(pkg: OpcPackage, t: Transform, own: { path: string; name: string }[], mainPath?: string, book = own, measures?: { was: Measure; now: Measure }): Promise<FollowedParts> {
  const parts: PartEdit[] = []
  const found: FollowedParts = { parts, headers: [], gone: [], removed: [] }
  // (a sort moves cells within a range: nothing outside the sheet refers to their places)
  if (t.kind === 'sort') return found
  const rw = rewriteFor(t)
  const formula = (f: string) => rw.formula(f, '')
  if (mainPath) parts.push(...(await editParts(pkg, [mainPath], (xml) => definedNames(xml, rw.name))))
  parts.push(...(await editParts(pkg, pkg.paths().filter(isChart), (xml) => chartFormulas(xml, formula))))
  const everywhere = t.kind === 'rename' || t.kind === 'drop'
  const ownPaths = new Set(own.map((s) => s.path))
  const bookRels = await Promise.all(book.map(async (s) => ({ path: s.path, name: s.name, rels: [...((await pkg.rels(s.path).catch(() => undefined))?.values() ?? [])] })))
  const of = (type: string) => bookRels.filter((s) => ownPaths.has(s.path)).flatMap((s) => s.rels.filter((r) => r.type.endsWith('/' + type) && !r.external).map((r) => r.target))
  if (t.kind === 'shift') {
    parts.push(...(await editParts(pkg, of('drawing'), (xml) => followDrawing(xml, t.shift, measures))))
    // the pivot tables of the sheet (where they are)
    parts.push(...(await editParts(pkg, of('pivotTable'), (xml) => followPivotLocation(xml, t.shift))))
  }
  const rename = t.kind === 'columns' ? columnRenamer(t.renames) : undefined
  const dropped: string[] = []
  for (const s of book) {
    const shift = t.kind === 'shift' && own.some((o) => o.path === s.path) ? t.shift : undefined
    for (const rel of (await pkg.rels(s.path).catch(() => undefined))?.values() ?? []) {
      if (!rel.type.endsWith('/table') || rel.external) continue
      const table = (xml: string) => {
        const next = followTable(xml, shift, (f, name) => (rename ? rename(f, name) : rw.formula(f, s.name)), found)
        if (next !== null) return next
        dropped.push(rel.target)
        found.removed.push({ path: s.path, id: rel.id })
        return xml
      }
      parts.push(...(await editParts(pkg, [rel.target], table)))
    }
  }
  if (dropped.length) parts.push(...(await dropParts(pkg, dropped)))
  // the pivot caches that read the cells (what they read)
  parts.push(...(await editParts(pkg, pkg.paths().filter(isPivotCache), (xml) => cacheSources(xml, rw))))
  // the cells form controls and shapes are linked to
  if (everywhere) parts.push(...(await editParts(pkg, pkg.paths().filter((p) => isCtrlProp(p) || isDrawing(p) || isVml(p)), links(formula))))
  else
    for (const s of bookRels) {
      const mine = (f: string) => rw.formula(f, s.name)
      const at = (type: string) => s.rels.filter((r) => r.type.endsWith('/' + type) && !r.external).map((r) => r.target)
      const linked = links(mine)
      // (the VML drawing, one part, takes its links and its places in one edit;
      // only the shifted sheet's own VML shapes move)
      const vml = (xml: string, path: string) => linked(t.kind === 'shift' && ownPaths.has(s.path) ? followVml(xml, t.shift) : xml, path)
      parts.push(...(await editParts(pkg, [...at('ctrlProp'), ...at('drawing')], linked)), ...(await editParts(pkg, at('vmlDrawing'), vml)))
    }
  return found
}

// ---------------------------------------------------------------- parts changed, as content

/** what a `PartEdit` changed, as content that another copy's text of the part takes (see `patchPart`) */
export interface PartPatch {
  path: string
  /** [the token before, the token before the change, after it, which of the like pairs it is in each text] */
  edits: [before: string, prev: string, next: string, nPrev: number, nNext: number][]
}

const tokens = (xml: string) => xml.match(/<(?:[^>"']|"[^"]*"|'[^']*')*>|[^<]+/g) ?? []

/** the values changed between the two texts of a part (they differ in values only: nothing is added or taken out) */
export function partPatch(e: PartEdit): PartPatch {
  const [a, b] = [tokens(e.prev), tokens(e.next)]
  const out: PartPatch = { path: e.path, edits: [] }
  if (a.length !== b.length) return out
  const [na, nb] = [new Map<string, number>(), new Map<string, number>()]
  const count = (m: Map<string, number>, before: string, token: string) => {
    const key = before + '\n' + token
    const n = m.get(key) ?? 0
    m.set(key, n + 1)
    return n
  }
  for (let i = 0; i < a.length; i++) {
    const [p, q] = [count(na, a[i - 1] ?? '', a[i]), count(nb, a[i - 1] ?? '', b[i])]
    if (a[i] !== b[i]) out.edits.push([a[i - 1] ?? '', a[i], b[i], p, q])
  }
  return out
}

/**
 * `xml` with the values of `patch` taken back (`which` 'prev') or made again, each where the part still holds what the
 * change left: found by the token before it and which of the like ones it is, so that a part that says more in other
 * places (a saved file's) takes the same change.
 */
export function patchPart(xml: string, patch: PartPatch, which: 'prev' | 'next'): string {
  const list = tokens(xml)
  const want = new Map<string, string>()
  for (const [before, prev, next, nPrev, nNext] of patch.edits) want.set(`${before}\n${which === 'prev' ? next : prev}\n${which === 'prev' ? nNext : nPrev}`, which === 'prev' ? prev : next)
  const seen = new Map<string, number>()
  let before = ''
  const out = list.map((token) => {
    const key = before + '\n' + token
    const n = seen.get(key) ?? 0
    seen.set(key, n + 1)
    before = token
    return want.get(`${key}\n${n}`) ?? token
  })
  return out.join('')
}

/**
 * A table after a change. Its formulas (of a calculated column, of the totals row) read as `formula` says. Rows or
 * columns of its sheet (`s`): its range, filter and sort move; a header or totals row deleted is one it has no more;
 * columns inserted in it or deleted from it are its own. Null: none of its cells is left.
 */
function followTable(xml: string, s: Shift | undefined, formula: (text: string, table: string) => string, found: FollowedParts): string | null {
  const nodes = parseRaw(xml)
  const table = rootEl(nodes)
  const ref = table && getAttr(table, 'ref')
  const at = ref ? areasOf(ref.replace(/\$/g, ''))?.[0] : undefined
  if (!table || !at) return xml
  const name = getAttr(table, 'displayName') ?? getAttr(table, 'name') ?? ''
  const next = s ? shiftSqref(ref!, [s]) : ref!
  if (next === null) {
    found.gone.push({ table: name, from: null, to: null })
    return null
  }
  let changed = false
  const list = kidOf(table, 'tableColumns')
  const cols = kidsOf(list, 'tableColumn')
  const deleted = (i: number) => !!s && s.delta < 0 && i >= s.at && i < s.at - s.delta
  const header = getAttr(table, 'headerRowCount') !== '0'
  // (formulas of a column are written for its first row of data: with that row gone, for the first one left)
  const first = at.r0 + (header ? 1 : 0)
  const skip = s?.axis === 'row' && deleted(first) ? s.at - s.delta - first : 0
  for (const col of cols) {
    for (const f of kidsOf(col)) {
      const kind = local(f.q)
      if (kind !== 'calculatedColumnFormula' && kind !== 'totalsRowFormula') continue
      const was = textContent(f)
      const from = kind === 'calculatedColumnFormula' && skip ? translateFormula(was, skip, 0) : was
      const now = formula(from, name)
      if (now === was) continue
      f.c = [escText(now)]
      changed = true
    }
  }
  if (!s) return changed ? serialize(nodes) : xml

  const to = areasOf(next)![0]
  const totals = Number(getAttr(table, 'totalsRowCount') ?? 0) > 0
  if (s.axis === 'row') {
    if (header && deleted(at.r0)) {
      setAttr(table, 'headerRowCount', '0')
      table.c = table.c.filter((c) => !(isNode(c) && local(c.q) === 'autoFilter'))
    }
    if (totals && deleted(at.r1)) table.a = table.a.replace(/\s+totalsRowCount\s*=\s*("[^"]*"|'[^']*')/, '')
  } else if (list && cols.length === at.c1 - at.c0 + 1) {
    const P = prefixOf(table.q)
    if (s.delta > 0 && s.at > at.c0 && s.at <= at.c1) {
      // columns inserted inside: each is a column of the table, named in its header row
      const names = new Set(cols.map((c) => (getAttr(c, 'name') ?? '').toLowerCase()))
      let id = Math.max(0, ...cols.map((c) => Number(getAttr(c, 'id')) || 0))
      const added: RNode[] = []
      for (let k = 0, n = cols.length + 1; k < s.delta; k++) {
        while (names.has(`column${n}`)) n++
        const column = `Column${n}`
        names.add(column.toLowerCase())
        added.push(el(P + 'tableColumn', { id: String(++id), name: column }))
        // (the sheet's own row, where the table moved to if rows moved before)
        if (header) found.headers.push({ r: at.r0, c: s.at + k, text: column })
      }
      list.c.splice(list.c.indexOf(cols[s.at - at.c0]), 0, ...added)
    } else if (s.delta < 0) {
      const gone = new Set<RChild>(cols.filter((_, i) => deleted(at.c0 + i)))
      for (const c of gone) found.gone.push({ table: name, from: decodeColumn(getAttr(c as RNode, 'name') ?? ''), to: null })
      if (gone.size) list.c = list.c.filter((c) => !gone.has(c))
    }
    if (getAttr(list, 'count') !== undefined) setAttr(list, 'count', String(kidsOf(list, 'tableColumn').length))
  }
  setAttr(table, 'ref', next.includes(':') ? next : `${next}:${next}`)

  const drop = (parent: RNode, child: RNode) => void parent.c.splice(parent.c.indexOf(child), 1)
  /** moves the `ref` of `n`; one with all its cells deleted goes from `parent` */
  const move = (parent: RNode, n: RNode): boolean => {
    const was = getAttr(n, 'ref')
    const now = was === undefined ? was : shiftSqref(was, [s])
    if (now === null) drop(parent, n)
    else if (now !== was) setAttr(n, 'ref', now!)
    return now !== null
  }
  const sorts = (parent: RNode) => {
    for (const st of kidsOf(parent, 'sortState')) {
      if (!move(parent, st)) continue
      const had = kidsOf(st, 'sortCondition')
      // (a sort by nothing is no sort)
      if (had.filter((c) => move(st, c)).length === 0 && had.length) drop(parent, st)
    }
  }
  sorts(table)
  const filter = kidOf(table, 'autoFilter')
  const had = filter && areasOf((getAttr(filter, 'ref') ?? '').replace(/\$/g, ''))?.[0]
  if (filter && move(table, filter)) {
    // (rows inserted above the totals row are rows of the table, below the last one its filter had)
    if (had && s.axis === 'row' && s.delta > 0 && s.at === at.r1 && had.r1 === at.r1 - 1 && totals) setAttr(filter, 'ref', areaText({ ...had, r1: to.r1 - 1 }))
    sorts(filter)
    // a filtered column is named by its place in the table: it keeps the column, wherever that is now
    for (const f of kidsOf(filter, 'filterColumn')) {
      const col = at.c0 + Number(getAttr(f, 'colId') ?? 0)
      const now = s.axis === 'col' ? shiftIndex(col, s) : col
      if (now === null) drop(filter, f)
      else setAttr(f, 'colId', String(now - to.c0))
    }
  }
  return serialize(nodes)
}

/** A pivot table after the shift: the cells it fills (`<location ref>`; the offsets of its header and data are relative to it). */
function followPivotLocation(xml: string, s: Shift): string {
  if (!xml.includes('location')) return xml
  const nodes = parseRaw(xml)
  const loc = kidOf(rootEl(nodes), 'location')
  const ref = loc && getAttr(loc, 'ref')
  if (!loc || !ref) return xml
  const next = shiftSqref(ref, [s])
  // all its cells deleted: left as it is (taking a pivot table out of a workbook is more than its part)
  if (next === null || next === ref) return xml
  setAttr(loc, 'ref', next)
  return serialize(nodes)
}

/**
 * A drawing after the shift: the cells its pictures and charts are anchored to moved. One that is to keep its size or
 * its place (`editAs`) gets the cells that keep it, by the sizes before and after (`measures`, see `anchors.ts`).
 */
function followDrawing(xml: string, s: Shift, measures?: { was: Measure; now: Measure }): string {
  if (measures) return fitDrawing(xml, measures.was, measures.now, s, (piece) => followDrawing(piece, s))
  const tag = s.axis === 'row' ? 'row' : 'col'
  const max = lastOf(s)
  // <xdr:row>12</xdr:row> inside <xdr:from> / <xdr:to>: a corner in a deleted row / column lands on the first one after
  return xml.replace(new RegExp(`(<((?:[\\w.-]+:)?)${tag}>)\\s*(\\d+)\\s*(</\\2${tag}>)`, 'g'), (all, open: string, _p: string, v: string, close: string) => {
    const x = Number(v)
    const y = Math.min(max, shiftIndex(x, s) ?? s.at)
    return y === x ? all : `${open}${y}${close}`
  })
}

/**
 * A VML drawing after the shift: the shapes of form controls and embedded objects moved (`<x:Anchor>`: column, offset,
 * row, offset of one corner, then of the other). The shapes of notes stay: they are written again from the notes.
 */
function followVml(xml: string, s: Shift): string {
  const corners = s.axis === 'row' ? [2, 6] : [0, 4]
  const max = lastOf(s)
  return xml.replace(/<((?:[\w.-]+:)?)ClientData\b[^>]*>[\s\S]*?<\/\1ClientData>/g, (data) =>
    /ObjectType\s*=\s*["']Note["']/.test(data)
      ? data
      : data.replace(/(<((?:[\w.-]+:)?Anchor)>)([^<]*)(<\/\2>)/g, (all, open: string, _name: string, text: string, close: string) => {
          const parts = text.split(',')
          if (parts.length !== 8) return all
          for (const i of corners) {
            const x = Number(parts[i])
            const y = Math.min(max, shiftIndex(x, s) ?? s.at)
            if (y !== x) parts[i] = parts[i].replace(/\d+/, String(y))
          }
          return `${open}${parts.join(',')}${close}`
        }),
  )
}

/** `sheetTail` of a sheet part held as text */
export function tailOfXml(xml: string): string {
  const m = /<\/(?:[\w.-]+:)?sheetData>|<(?:[\w.-]+:)?sheetData\s*\/>/.exec(xml)
  return m ? xml.slice(m.index + m[0].length) : ''
}

/**
 * The text of a sheet part from the end of its rows on (the filters, validations, conditional formats… after
 * `</sheetData>`), read without holding the rows.
 */
export async function sheetTail(pkg: OpcPackage, path: string): Promise<string> {
  const reader = (await pkg.plainStream(path)).getReader()
  const dec = new TextDecoder()
  let tail = ''
  let found = false
  for (;;) {
    const { done, value } = await reader.read()
    const text = done ? dec.decode() : dec.decode(value, { stream: true })
    if (found) tail += text
    else {
      // (the closing tag may straddle two reads: the end of the last one is kept)
      const s = tail + text
      const m = /<\/(?:[\w.-]+:)?sheetData>|<(?:[\w.-]+:)?sheetData\s*\/>/.exec(s)
      if (m) {
        found = true
        tail = s.slice(m.index + m[0].length)
      } else tail = s.slice(-32)
    }
    if (done) break
  }
  return found ? tail : ''
}

/** Formula text rewriting (fill/copy, row/col insert/delete, sheet rename) and dependency extraction. */
import { bracketed } from './structured'
import { tokenize, type Token } from './lexer'
import { parseFormula, type Ast, type WrittenOut } from './parser'
import { fmtRef, normalizeRef, quoteSheet, refInBounds, sameSheet, type RefAddr } from './refs'
import { MAX_COL, MAX_REF_ROW, MAX_ROW, type CellRef, type RangeRef } from './types'

/** Re-emit `text`, replacing tokens for which `map` returns a string. Unlexable text is returned unchanged. */
function rewrite(text: string, map: (t: Token) => string | undefined): string {
  const lead = text.startsWith('=') ? '=' : ''
  const src = text.slice(lead.length)
  let toks: Token[]
  try {
    toks = tokenize(src)
  } catch {
    return text
  }
  let out = lead
  let pos = 0
  for (const t of toks) {
    const rep = map(t)
    if (rep === undefined) continue
    out += src.slice(pos, t.s) + rep
    pos = t.e
  }
  return out + src.slice(pos)
}

const refError = (t: Token & { t: 'ref' }) => (t.ref.sheet === undefined ? '' : `${t.sheetText ?? quoteSheet(t.ref.sheet)}!`) + '#REF!'

function translateRef(t: Token & { t: 'ref' }, dr: number, dc: number): string {
  const a: RefAddr = { ...t.ref }
  if (a.kind !== 'cols') {
    if (!a.ar0) a.r0 += dr
    if (!a.ar1) a.r1 += dr
  }
  if (a.kind !== 'rows') {
    if (!a.ac0) a.c0 += dc
    if (!a.ac1) a.c1 += dc
  }
  // (a reference past Excel's last row, to a row of a large text file, may move on past it)
  if (!refInBounds(a, t.ref.r1 > MAX_ROW ? MAX_REF_ROW : MAX_ROW)) return refError(t)
  return fmtRef(normalizeRef(a), t.sheetText)
}

/** Copy/fill: shift relative parts of every reference by (dr, dc). Out-of-sheet results become #REF!. */
export function translateFormula(text: string, dr: number, dc: number): string {
  if (!dr && !dc) return text
  return rewrite(text, (t) => (t.t === 'ref' ? translateRef(t, dr, dc) : undefined))
}

/**
 * `translateFormula` of one text by many offsets (the cells of a shared formula): the text is read once.
 * Unlexable text is returned unchanged, as there.
 */
export function translator(text: string): (dr: number, dc: number) => string {
  const lead = text.startsWith('=') ? '=' : ''
  const src = text.slice(lead.length)
  let refs: (Token & { t: 'ref' })[]
  try {
    refs = tokenize(src).filter((t): t is Token & { t: 'ref' } => t.t === 'ref')
  } catch {
    return () => text
  }
  // the text between the references, kept as it is
  const between: string[] = []
  let pos = 0
  for (const t of refs) {
    between.push(src.slice(pos, t.s))
    pos = t.e
  }
  const tail = src.slice(pos)
  return (dr, dc) => {
    if (!dr && !dc) return text
    let out = lead
    for (let i = 0; i < refs.length; i++) out += between[i] + translateRef(refs[i], dr, dc)
    return out + tail
  }
}

/** New [lo, hi] after inserting (delta>0) / deleting (delta<0) at `at`; null when entirely deleted. */
function shiftSpan(lo: number, hi: number, at: number, delta: number, max: number): [number, number] | null {
  if (delta > 0) {
    if (lo >= at) lo += delta
    if (hi >= at) hi += delta
    if (lo > max) return null
    return [lo, Math.min(hi, max)]
  }
  const n = -delta
  const end = at + n
  if (hi < at) return [lo, hi]
  if (lo >= end) return [lo - n, hi - n]
  if (lo >= at && hi < end) return null
  return [lo < at ? lo : at, hi >= end ? hi - n : at - 1]
}

export interface ShiftOp {
  /** sheet whose rows/cols change (undefined: the formula's own sheet) */
  sheet?: string
  /** sheet the formula lives on (unqualified refs belong to it; undefined: same as `sheet`) */
  formulaSheet?: string
  axis: 'row' | 'col'
  /** 0-based index of the first inserted/deleted row/col */
  at: number
  /** >0 insert count, <0 delete count */
  delta: number
  /** the `rowLimit` of the sheet that moved, where it is not Excel's: a reference moved past the last of Excel's stays one */
  rows?: number
  /**
   * only the fixed (`$`) rows / columns follow: the formula of cells that are no more, whose relative references are
   * distances from where those were
   */
  fixed?: boolean
}

/** whether the sheet that moved holds more rows than Excel's */
const longSheet = (op: { rows?: number }) => (op.rows ?? 0) > MAX_ROW + 1

/** a reference after rows / columns moved: null when all it read is gone, undefined when it reads as before */
function shiftRef(ref: RefAddr, axis: 'row' | 'col', at: number, delta: number, long: boolean, fixed?: boolean): RefAddr | null | undefined {
  if (axis === 'row' ? ref.kind === 'cols' : ref.kind === 'rows') return undefined
  const a: RefAddr = { ...ref }
  if (axis === 'row') {
    const s = shiftSpan(a.r0, a.r1, at, delta, long || a.r1 > MAX_ROW ? MAX_REF_ROW : MAX_ROW)
    if (!s) return fixed && !a.ar0 && !a.ar1 ? undefined : null
    ;[a.r0, a.r1] = fixed ? [a.ar0 ? s[0] : a.r0, a.ar1 ? s[1] : a.r1] : s
  } else {
    const s = shiftSpan(a.c0, a.c1, at, delta, MAX_COL)
    if (!s) return fixed && !a.ac0 && !a.ac1 ? undefined : null
    ;[a.c0, a.c1] = fixed ? [a.ac0 ? s[0] : a.c0, a.ac1 ? s[1] : a.c1] : s
  }
  return a.r0 === ref.r0 && a.r1 === ref.r1 && a.c0 === ref.c0 && a.c1 === ref.c1 ? undefined : a
}

/**
 * `shiftFormula` for the text of a defined name: its relative parts say how far from the cell that uses it, which
 * rows and columns inserted or deleted do not change (see `movedBy`); only the `$` parts follow the cells.
 */
export function shiftName(text: string, op: ShiftOp): string {
  if (!op.delta) return text
  return rewrite(text, (t) => {
    if (t.t !== 'ref' || t.ref.sheet === undefined || op.sheet === undefined || !sameSheet(t.ref.sheet, op.sheet)) return undefined
    const [f0, f1] = op.axis === 'row' ? [t.ref.ar0, t.ref.ar1] : [t.ref.ac0, t.ref.ac1]
    if (!f0 && !f1) return undefined
    const a = shiftRef(t.ref, op.axis, op.at, op.delta, longSheet(op))
    if (!a) return a === null ? refError(t) : undefined
    if (op.axis === 'row') [a.r0, a.r1] = [f0 ? a.r0 : t.ref.r0, f1 ? a.r1 : t.ref.r1]
    else [a.c0, a.c1] = [f0 ? a.c0 : t.ref.c0, f1 ? a.c1 : t.ref.c1]
    return fmtRef(a, t.sheetText)
  })
}

/** Rewrite references after inserting/deleting rows or columns. */
export function shiftFormula(text: string, op: ShiftOp): string {
  if (!op.delta) return text
  const affects = (refSheet: string | undefined): boolean => {
    if (op.sheet === undefined) return refSheet === undefined || (op.formulaSheet !== undefined && sameSheet(refSheet, op.formulaSheet))
    const s = refSheet ?? op.formulaSheet
    return s === undefined || sameSheet(s, op.sheet)
  }
  return rewrite(text, (t) => {
    if (t.t !== 'ref' || !affects(t.ref.sheet)) return undefined
    const a = shiftRef(t.ref, op.axis, op.at, op.delta, longSheet(op), op.fixed)
    return a === undefined ? undefined : a === null ? refError(t) : fmtRef(a, t.sheetText)
  })
}

/**
 * `shiftFormula` through many changes one after another, the text read once. `fixed(k)`: whether only the `$` parts
 * follow the `k`th of them.
 */
export function shiftFormulaBy(text: string, ops: readonly ShiftOp[], fixed: (k: number) => boolean | undefined): string {
  return rewrite(text, (t) => {
    if (t.t !== 'ref') return undefined
    let a = t.ref
    // (as `shiftRef`, on numbers: the reference is made once, after the last of them)
    let { r0, c0, r1, c1 } = a
    let changed = false
    for (let k = 0; k < ops.length; k++) {
      const { axis, at, delta, sheet, formulaSheet } = ops[k]
      const row = axis === 'row'
      // (all of it before the place: as it was)
      if (!delta || (row ? r1 < at || a.kind === 'cols' : c1 < at || a.kind === 'rows')) continue
      const of = a.sheet ?? formulaSheet
      if (of !== undefined && of !== sheet && !sameSheet(of, sheet!)) continue
      const lo = row ? r0 : c0
      const hi = row ? r1 : c1
      const s = shiftSpan(lo, hi, at, delta, !row ? MAX_COL : hi > MAX_ROW || longSheet(ops[k]) ? MAX_REF_ROW : MAX_ROW)
      const only = fixed(k)
      const [absLo, absHi] = row ? [a.ar0, a.ar1] : [a.ac0, a.ac1]
      if (!s) {
        if (only && !absLo && !absHi) continue
        return refError(t)
      }
      const from = only && !absLo ? lo : s[0]
      const to = only && !absHi ? hi : s[1]
      if (from === lo && to === hi) continue
      changed = true
      if (row) [r0, r1] = [from, to]
      else [c0, c1] = [from, to]
      // (only its `$` end followed, past the other one: the ends in order, each with its `$`, as the text would be read)
      if (from > to) ({ r0, c0, r1, c1 } = a = normalizeRef({ ...a, r0, c0, r1, c1 }))
    }
    return changed ? fmtRef({ ...a, r0, c0, r1, c1 }, t.sheetText) : undefined
  })
}

/** cells moved from one place to another (cut and pasted): the block, as it was, and how far it went */
export interface MoveOp {
  from: string
  to: string
  r0: number
  c0: number
  r1: number
  c1: number
  dr: number
  dc: number
  /** only the fixed (`$`) rows / columns go along (see `ShiftOp.fixed`) */
  fixed?: boolean
}

/** how far the cells a formula is read for are from the one it is written for: the first and last of them */
export interface Sweep {
  r0: number
  c0: number
  r1: number
  c1: number
}

const NO_SWEEP: Sweep = { r0: 0, c0: 0, r1: 0, c1: 0 }

/** the references a formula names */
export function refsIn(text: string): RefAddr[] {
  const out: RefAddr[] = []
  rewrite(text, (t) => {
    if (t.t === 'ref') out.push(t.ref)
    return undefined
  })
  return out
}

/**
 * Rewrite references after cells were moved: a reference to cells of the block (all of them inside it) follows them,
 * the others stay. `home`: the sheet the formula is on now; `was`: the sheet it was on, for a formula that moved with
 * the block to another sheet (what it read of its old sheet, it still reads there).
 * `keep`: a reference that names its sheet goes on naming it, on that sheet too: a series of a chart or the data of a
 * sparkline has to, and what does not move is left as written.
 * `sweep`: for the formula of a rule (conditional format, validation), which is written for one cell and read by
 * others: how far those are from it. A reference stands for every cell it reads for one of them (a `$` part does not
 * sweep), and follows only when all of those are in the block.
 */
export function moveRefsInFormula(text: string, op: MoveOp, home: string, was = home, keep = false, sweep?: Sweep, only?: (a: RefAddr) => boolean): string {
  return rewrite(text, (t) => {
    if (t.t !== 'ref' || (only && !only(t.ref))) return undefined
    const a = t.ref
    const sheet = a.sheet ?? was
    const s = sweep ?? NO_SWEEP
    // the first and last row (column) read, by any of the cells the formula is read for
    const inside =
      sameSheet(sheet, op.from) && (a.kind === 'cell' || a.kind === 'area') &&
      Math.min(a.r0 + (a.ar0 ? 0 : s.r0), a.r1 + (a.ar1 ? 0 : s.r0)) >= op.r0 && Math.max(a.r0 + (a.ar0 ? 0 : s.r1), a.r1 + (a.ar1 ? 0 : s.r1)) <= op.r1 &&
      Math.min(a.c0 + (a.ac0 ? 0 : s.c0), a.c1 + (a.ac1 ? 0 : s.c0)) >= op.c0 && Math.max(a.c0 + (a.ac0 ? 0 : s.c1), a.c1 + (a.ac1 ? 0 : s.c1)) <= op.c1
    const target = inside ? op.to : sheet
    const local = sameSheet(target, home) && !(keep && a.sheet !== undefined)
    // as written: nothing of it moved, and it names its sheet as it has to
    if (!inside && (a.sheet === undefined) === local) return undefined
    const goes = (fixed: boolean, by: number) => (op.fixed && !fixed ? 0 : by)
    const b: RefAddr = inside ? { ...a, r0: a.r0 + goes(a.ar0, op.dr), r1: a.r1 + goes(a.ar1, op.dr), c0: a.c0 + goes(a.ac0, op.dc), c1: a.c1 + goes(a.ac1, op.dc) } : { ...a }
    return fmtRef({ ...b, sheet: local ? undefined : target }, !local && a.sheet !== undefined && sameSheet(a.sheet, target) ? t.sheetText : undefined)
  })
}

/** whether a sheet qualifier names the sheet: alone, or as an end of a 3-D reference `First:Last` */
function namesSheet(q: string, name: string): boolean {
  if (sameSheet(q, name)) return true
  const at = q.indexOf(':')
  return at > 0 && (sameSheet(q.slice(0, at), name) || sameSheet(q.slice(at + 1), name))
}

/**
 * The sheets of a 3-D reference `First:Last` once `name`, one of its ends, is deleted: that end is the sheet next to
 * it towards the other one, in the order of the tabs (`order`, with the deleted one still in it). Undefined: no sheet
 * is left, or one of the ends is not a tab.
 */
function withoutEnd(q: string, name: string, order: readonly string[]): string | undefined {
  const at = q.indexOf(':')
  if (at < 0) return undefined
  const ends = [q.slice(0, at), q.slice(at + 1)]
  const gone = sameSheet(ends[0], name) ? 0 : 1
  const other = ends[1 - gone]
  const [i, j] = [name, other].map((x) => order.findIndex((s) => sameSheet(s, x)))
  if (i < 0 || j < 0 || i === j) return undefined
  const next = order[i + Math.sign(j - i)]
  if (sameSheet(next, other)) return other
  ends[gone] = next
  return ends.join(':')
}

/** the sheet qualifier a reference has once `name` is deleted (null: none is left of what it read, undefined: not of it) */
function withoutSheet(q: string, name: string, order: readonly string[]): string | null | undefined {
  return namesSheet(q, name) ? (withoutEnd(q, name, order) ?? null) : undefined
}

/**
 * References to a sheet that is no more (deleted): each becomes #REF!, as the names and errors qualified by it. A 3-D
 * reference that ends on it goes on over the sheets that are left of it (`order`: the sheets' names in the order of
 * the tabs, before the deletion; without it such a reference is #REF! too).
 */
export function dropSheetInFormula(text: string, name: string, order: readonly string[] = []): string {
  return rewrite(text, (t) => {
    if (t.t === 'ref' && t.ref.sheet !== undefined) {
      const left = withoutSheet(t.ref.sheet, name, order)
      if (left !== undefined) return left === null ? '#REF!' : fmtRef({ ...t.ref, sheet: left })
    }
    if ((t.t === 'err' || t.t === 'name') && t.sheet !== undefined && sameSheet(t.sheet, name)) return '#REF!'
    return undefined
  })
}

/** a column of a table is called otherwise (`to`) or is no more (`to` null); `from` null: the table is no more */
export interface ColumnRename {
  table: string
  from: string | null
  to: string | null
}

/** `'` is written before the characters a column name cannot hold as they are */
const escapeColumn = (s: string) => s.replace(/[[\]#']/g, "'$&")
/** a name that is bracketed on its own, also where it is the only column named: `T[[a.b]]` */
const SPECIAL = /^[\s@]|\s$|[\t\n\r,:.[\]#'"{}$^&*+=\-<>/]/

/**
 * Structured references after columns of tables got other names or went, and tables went: what names a column says
 * its name of now, what names something that is gone is #REF!. All names at once, so that two columns can swap
 * theirs. `here`: the table the formula's cell is in, which a reference without a table name is of.
 */
export function columnRenamer(renames: ColumnRename[]): (text: string, here?: string) => string {
  // by table: the new name of each column that has one (null: the table is gone)
  const tables = new Map<string, Map<string, string | null> | null>()
  for (const x of renames) {
    const key = x.table.toLowerCase()
    if (x.from === null) tables.set(key, null)
    else if (x.from !== x.to && tables.get(key) !== null) {
      let columns = tables.get(key)
      if (!columns) tables.set(key, (columns = new Map()))
      columns.set(x.from.toLowerCase(), x.to)
    }
  }
  return (text, here) => {
    if (!tables.size) return text
    let params: Set<string> | undefined
    return rewrite(text, (t) => {
      if (t.t !== 'name' || t.sheet !== undefined) return undefined
      const open = t.v.indexOf('[')
      const table = open < 0 ? t.v : open > 0 ? t.v.slice(0, open) : here
      const columns = table === undefined ? undefined : tables.get(table.toLowerCase())
      if (columns === undefined) return undefined
      // (an optional parameter of LAMBDA is written in brackets too: `[y]` is no column)
      if (open === 0 && /\bLAMBDA\s*\(/i.test(text)) {
        try {
          if ((params ??= parameters(parseFormula(text))).has(t.v.slice(1, -1).trim().toLowerCase())) return undefined
        } catch {
          return undefined
        }
      }
      if (columns === null) return '#REF!'
      if (open < 0 || !t.v.endsWith(']')) return undefined
      let changed = false
      let gone = false
      const renamed = (written: string): string | undefined => {
        const to = columns.get(written.replace(/'([\s\S])/g, '$1').toLowerCase())
        if (to === undefined) return undefined
        changed = true
        if (to === null) gone = true
        return to ?? ''
      }
      let inner = t.v.slice(open + 1, -1)
      if (bracketed(inner)) {
        inner = inner.replace(/\[((?:'[\s\S]|[^[\]'])*)\]/g, (all, name: string) => {
          const to = name.trim().startsWith('#') ? undefined : renamed(name)
          return to === undefined ? all : `[${escapeColumn(to)}]`
        })
      } else {
        const [, at, name] = /^\s*(@?)\s*([\s\S]*?)\s*$/.exec(inner)!
        const to = name && !name.startsWith('#') ? renamed(name) : undefined
        if (to !== undefined) inner = at + (SPECIAL.test(to) ? `[${escapeColumn(to)}]` : to)
      }
      return gone ? '#REF!' : changed ? `${t.v.slice(0, open + 1)}${inner}]` : undefined
    })
  }
}

/** formulas with the tables of `names` (by their names in lower case) called what it says: `SUM(Old)`, `Old[Qty]` */
export function tableRenamer(names: Map<string, string>): (text: string) => string {
  return (text) =>
    !names.size
      ? text
      : rewrite(text, (t) => {
          if (t.t !== 'name' || t.sheet !== undefined) return undefined
          const open = t.v.indexOf('[')
          const to = open === 0 ? undefined : names.get((open < 0 ? t.v : t.v.slice(0, open)).toLowerCase())
          return to === undefined ? undefined : to + (open < 0 ? '' : t.v.slice(open))
        })
}

/** the sheet qualifier a reference has once `oldName` is called `newName` (undefined: not of it) */
function renamedSheet(q: string, oldName: string, newName: string): string | undefined {
  if (sameSheet(q, oldName)) return newName
  if (!q.includes(':') || !namesSheet(q, oldName)) return undefined
  const at = q.indexOf(':')
  return [q.slice(0, at), q.slice(at + 1)].map((x) => (sameSheet(x, oldName) ? newName : x)).join(':')
}

/** Rename sheet qualifiers (`Old!A1`, `'Old'!A1:B2`, `Old!#REF!`, `Old!Name`, `Old:Last!A1`). */
export function renameSheetInFormula(text: string, oldName: string, newName: string): string {
  const pre = `${quoteSheet(newName)}!`
  return rewrite(text, (t) => {
    if (t.t === 'ref' && t.ref.sheet !== undefined) {
      const to = renamedSheet(t.ref.sheet, oldName, newName)
      if (to !== undefined) return fmtRef({ ...t.ref, sheet: to })
    }
    if ((t.t === 'err' || t.t === 'name') && t.sheet !== undefined && sameSheet(t.sheet, oldName)) return pre + t.v
    return undefined
  })
}

/** a change of rows, columns or sheets as references follow it: sheets by `path`, called `name` when it was made */
export type RefChange =
  | { kind: 'shift'; path: string; name: string; axis: 'row' | 'col'; at: number; n: number; rows?: number }
  | { kind: 'rename'; name: string; to: string }
  | { kind: 'drop'; name: string; order: readonly string[] }

/** what of a formula a change can rewrite: a reference, or a name or error that says its sheet */
interface Part {
  /** the path of the sheet the formula is on: its references without a sheet are of that one */
  home: string
  /** the reference, while it is one */
  ref?: RefAddr
  sheetText?: string
  /** else the error or name, and the sheet it says */
  word?: string
  sheet?: string
  /** `sheet`, or the sheet of `ref`, in lower case */
  key?: string
  /** as it reads now (undefined: as it was written) */
  now?: string
}

/**
 * The formulas after all of `changes`, as `shiftFormula`, `renameSheetInFormula` and `dropSheetInFormula` one after
 * the other give them, each formula read once and written once: a reference goes through the changes as numbers, and
 * one that many formulas name goes through them once. Not for every formula: see `followsOneByOne`.
 */
export function followFormulas(formulas: readonly { text: string; home: string }[], changes: readonly RefChange[]): string[] {
  const parts = new Map<string, Part>()
  const low = (x: string | undefined) => x?.toLowerCase()
  const read = formulas.map(({ text, home }) => {
    const lead = text.startsWith('=') ? '=' : ''
    const src = text.slice(lead.length)
    let toks: Token[]
    try {
      toks = tokenize(src)
    } catch {
      return undefined
    }
    const at: { s: number; e: number; part: Part }[] = []
    for (const t of toks) {
      if (t.t !== 'ref' && !((t.t === 'err' || t.t === 'name') && t.sheet !== undefined)) continue
      const id = `${home}\u0000${src.slice(t.s, t.e)}`
      let part = parts.get(id)
      if (!part) {
        part = t.t === 'ref' ? { home, ref: t.ref, sheetText: t.sheetText, key: low(t.ref.sheet) } : { home, word: t.v as string, sheet: (t as { sheet?: string }).sheet, key: low((t as { sheet?: string }).sheet) }
        parts.set(id, part)
      }
      at.push({ s: t.s, e: t.e, part })
    }
    return { lead, src, at }
  })
  const all = [...parts.values()]
  for (const c of changes) {
    const name = c.name.toLowerCase()
    for (const p of all) {
      const a = p.ref
      if (c.kind === 'shift') {
        if (!a || !c.n || (p.key === undefined ? p.home !== c.path : p.key !== name)) continue
        const to = shiftRef(a, c.axis, c.at, c.n, longSheet(c))
        if (to === undefined) continue
        if (to) [p.ref, p.now] = [to, fmtRef(to, p.sheetText)]
        else {
          // (as `refError` writes it: a later rename or deletion of its sheet finds an error that says a sheet)
          p.now = (a.sheet === undefined ? '' : `${p.sheetText ?? quoteSheet(a.sheet)}!`) + '#REF!'
          ;[p.ref, p.word, p.sheet] = [undefined, '#REF!', a.sheet]
        }
        continue
      }
      // (a 3-D reference names two sheets)
      if (p.key === undefined || (p.key !== name && !(a && p.key.includes(':')))) continue
      if (a) {
        const to = c.kind === 'rename' ? renamedSheet(a.sheet!, c.name, c.to) : withoutSheet(a.sheet!, c.name, c.order)
        if (to === undefined) continue
        if (to === null) [p.ref, p.word, p.sheet, p.key, p.now] = [undefined, '#REF!', undefined, undefined, '#REF!']
        else {
          p.ref = { ...a, sheet: to }
          ;[p.sheetText, p.key, p.now] = [undefined, to.toLowerCase(), fmtRef(p.ref)]
        }
      } else if (c.kind === 'rename') [p.sheet, p.key, p.now] = [c.to, c.to.toLowerCase(), `${quoteSheet(c.to)}!${p.word}`]
      else [p.word, p.sheet, p.key, p.now] = ['#REF!', undefined, undefined, '#REF!']
    }
  }
  return read.map((f, i) => {
    if (!f || f.at.every((x) => x.part.now === undefined)) return formulas[i].text
    let out = f.lead
    let pos = 0
    for (const { s, e, part } of f.at) {
      out += f.src.slice(pos, s) + (part.now ?? f.src.slice(s, e))
      pos = e
    }
    return out + f.src.slice(pos)
  })
}

/**
 * Whether a formula is one `followFormulas` does not do, and each change has to rewrite in turn: with `tables` (columns
 * of tables go), one that names something; and one with a spill (`A1#`) always, since `#REF!#`, which a deletion makes
 * of it, is not read again by the changes after.
 */
export function followsOneByOne(text: string, tables: boolean): boolean {
  let one = false
  rewrite(text, (t) => {
    if ((tables && t.t === 'name' && t.sheet === undefined) || (t.t === 'op' && t.v === '#')) one = true
    return undefined
  })
  return one
}

/**
 * Functions newer than the file format (Excel 2010 and later): a file names them with a prefix, and Excel takes one
 * written without for a name it does not know (#NAME?).
 */
const FUTURE = new Set(
  (
    'ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW ' +
    'CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH ' +
    'COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FILTERXML FLOOR.MATH ' +
    'FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE ' +
    'GAUSS HSTACK HYPGEOM.DIST IFNA IFS IMAGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOMITTED ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV ' +
    'MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC ' +
    'PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI POISSON.DIST QUARTILE.EXC QUARTILE.INC QUERYSTRING RANDARRAY RANK.AVG RANK.EQ REDUCE RRI SCAN SEC SECH SEQUENCE ' +
    'SHEET SHEETS SINGLE SKEW.P SORTBY STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW ' +
    'UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST ' +
    'ANCHORARRAY GROUPBY PIVOTBY PERCENTOF TRIMRANGE REGEXTEST REGEXEXTRACT REGEXREPLACE TRANSLATE DETECTLANGUAGE STOCKHISTORY ENCODEURL ' +
    'IMPORTCSV IMPORTTEXT'
  ).split(' '),
)
/** these are of the worksheet namespace as well */
const FUTURE_WS = new Set(['FILTER', 'SORT'])

/** for each `(` the place of the `)` that closes it, and the other way round (-1: none) */
function brackets(toks: Token[]): Int32Array {
  const match = new Int32Array(toks.length).fill(-1)
  const open: number[] = []
  toks.forEach((t, i) => {
    if (t.t !== 'punc') return
    if (t.v === '(') open.push(i)
    else if (t.v === ')' && open.length) {
      const k = open.pop()!
      match[k] = i
      match[i] = k
    }
  })
  return match
}

/**
 * `@x` and `x#` as a file writes them: `SINGLE(x)`, `ANCHORARRAY(x)`, of what the formula is read to apply them to. One
 * that cannot be read stays as it is.
 */
function withoutAt(text: string): string {
  if (!text.includes('@') && !text.includes('#')) return text
  const lead = text.startsWith('=') ? 1 : 0
  const written: WrittenOut[] = []
  try {
    // (an @ or # inside the brackets of a structured reference is part of its name, not an operator: not worth reading for)
    if (!tokenize(text.slice(lead)).some((t) => t.t === 'op' && (t.v === '@' || t.v === '#'))) return text
    parseFormula(text, written)
  } catch {
    return text
  }
  // (an operator is read after those inside what it applies to: at one place, the outer one opens first and closes last)
  const opens = new Map<number, string>()
  const closes = new Map<number, string>()
  const ops = new Map<number, string>()
  for (const { op, at, from, to } of written) {
    if (op === '@') {
      ops.set(at, '_xlfn.SINGLE(')
      closes.set(to, (closes.get(to) ?? '') + ')')
    } else {
      opens.set(from, '_xlfn.ANCHORARRAY(' + (opens.get(from) ?? ''))
      ops.set(at, ')')
    }
  }
  let out = text.slice(0, lead)
  let pos = 0
  const src = text.slice(lead)
  for (const p of [...new Set([...opens.keys(), ...ops.keys(), ...closes.keys()])].sort((x, y) => x - y)) {
    out += src.slice(pos, p) + (closes.get(p) ?? '') + (opens.get(p) ?? '') + (ops.get(p) ?? '')
    pos = ops.has(p) ? p + 1 : p
  }
  return out + src.slice(pos)
}

/** the names LET and LAMBDA give values and parameters in a formula (lower case) */
function parameters(ast: Ast, out = new Set<string>()): Set<string> {
  const name = (n: Ast | undefined) => {
    if (n?.type === 'name' && n.sheet === undefined) out.add(n.name.replace(/^\[|\]$/g, '').trim().toLowerCase())
  }
  switch (ast.type) {
    case 'call':
      if (ast.name === 'LET') for (let i = 0; i + 1 < ast.args.length; i += 2) name(ast.args[i])
      else if (ast.name === 'LAMBDA') ast.args.slice(0, -1).forEach(name)
      ast.args.forEach((a) => parameters(a, out))
      break
    case 'invoke':
      parameters(ast.fn, out)
      ast.args.forEach((a) => parameters(a, out))
      break
    case 'unary':
    case 'percent':
      parameters(ast.arg, out)
      break
    case 'binary':
    case 'range':
      parameters(ast.left, out)
      parameters(ast.right, out)
      break
    case 'union':
      ast.items.forEach((a) => parameters(a, out))
      break
  }
  return out
}

/** The names of LET and the parameters of LAMBDA as a file writes them: with the prefix `_xlpm.` (Excel takes one without for a defined name). */
function withParameterPrefixes(text: string): string {
  if (!/\b(?:LET|LAMBDA)\s*\(/i.test(text)) return text
  let params: Set<string>
  try {
    params = parameters(parseFormula(text))
  } catch {
    return text
  }
  if (!params.size) return text
  const lead = text.startsWith('=') ? 1 : 0
  return rewrite(text, (t) => {
    const src = text.slice(t.s + lead, t.e + lead)
    if (t.t === 'name' && t.sheet === undefined && !/^\[?_xlpm\./i.test(src)) {
      const optional = /^\[.*\]$/.test(src)
      const bare = optional ? src.slice(1, -1).trim() : src
      if (params.has(bare.toLowerCase())) return optional ? `[_xlpm.${bare}]` : `_xlpm.${bare}`
    }
    // a name of LET called as a function
    if (t.t === 'func' && !src.startsWith('_') && params.has(src.toLowerCase())) return `_xlpm.${src}`
    return undefined
  })
}

/**
 * Structured references to the row of the formula as a file writes them: `Table[@Qty]` is `Table[[#This Row],[Qty]]`,
 * and one without a table (`[@Qty]`) names the table the formula is in (`table`).
 */
function withThisRow(text: string, table: string | undefined): string {
  if (!text.includes('[@') && !(table !== undefined && text.includes('['))) return text
  // (an optional parameter of LAMBDA is written in brackets too: `[y]` is no column)
  let params: Set<string> | undefined
  if (/\bLAMBDA\s*\(/i.test(text)) {
    try {
      params = parameters(parseFormula(text))
    } catch {
      return text
    }
  }
  return rewrite(text, (t) => {
    if (t.t !== 'name' || t.sheet !== undefined) return undefined
    const open = t.v.indexOf('[')
    if (open < 0 || !t.v.endsWith(']')) return undefined
    if (open === 0 && params?.has(t.v.slice(1, -1).trim().toLowerCase())) return undefined
    const name = open > 0 ? t.v.slice(0, open) : table
    if (name === undefined) return undefined
    const inner = t.v.slice(open + 1, -1).trim()
    if (!inner.startsWith('@')) return open > 0 ? undefined : `${name}[${inner}]`
    const rest = inner.slice(1).trim()
    return `${name}[${rest === '' ? '#This Row' : `[#This Row],${rest.startsWith('[') ? rest : `[${rest}]`}`}]`
  })
}

/** whether a file gives the function a prefix */
const isNew = (name: string): boolean => FUTURE.has(name.toUpperCase()) || FUTURE_WS.has(name.toUpperCase())

/** whether the text may call a function that has a prefix in a file, by the words before its brackets */
function callsNew(text: string): boolean {
  if (!text.includes('(')) return false
  // (a word that ends at no bracket is taken whole too: not looked at again from each of its letters)
  for (const [word] of text.matchAll(/[A-Za-z][\w.]*\(?/g)) {
    if (word.endsWith('(') && isNew(word.slice(0, -1))) return true
  }
  return false
}

/**
 * The formula as a file holds it: the functions newer than the format given their prefix (one typed has none), the
 * operators and shorthands a file has no word for written out. `table`: the table the formula's cell is in.
 * A sheet holds its formulas so too (`SheetData.formulas`), whether they were typed or read: copies that share a
 * workbook compare them as text. What a person reads is `stripFunctionPrefixes` of it.
 */
export function withFunctionPrefixes(text: string, table?: string): string {
  text = withParameterPrefixes(withoutAt(withThisRow(text, table)))
  if (!callsNew(text)) return text
  return rewrite(text, (t) => {
    if (t.t !== 'func') return undefined
    const src = text.slice(text.startsWith('=') ? t.s + 1 : t.s, text.startsWith('=') ? t.e + 1 : t.e)
    if (src.startsWith('_')) return undefined
    if (FUTURE.has(t.v)) return `_xlfn.${src}`
    if (FUTURE_WS.has(t.v)) return `_xlfn._xlws.${src}`
    return undefined
  })
}

/**
 * The operators a file writes as functions, as they are typed: `SINGLE(A1:A3)` is `@A1:A3`, `ANCHORARRAY(A1)` is
 * `A1#`. Only where the argument is one reference, name or call, and where all of them are read the same again
 * (`SINGLE(A1):B9` is not `@A1:B9`): else they stay words.
 */
function withOperators(text: string): string {
  if (!/(?:SINGLE|ANCHORARRAY)\(/i.test(text)) return text
  const src = text.startsWith('=') ? text.slice(1) : text
  let toks: Token[]
  try {
    toks = tokenize(src).filter((t) => t.t !== 'ws')
  } catch {
    return text
  }
  const match = brackets(toks)
  const edits = new Map<number, string>()
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i]
    if (t.t !== 'func' || (t.v !== 'SINGLE' && t.v !== 'ANCHORARRAY')) continue
    const end = match[i + 1] ?? -1
    if (end < 0) continue
    const inner = toks[i + 2]
    const one = end === i + 3 && (inner.t === 'ref' || inner.t === 'name')
    const call = inner.t === 'func' && match[i + 3] === end - 1
    if (t.v === 'ANCHORARRAY' ? !one : !one && !call) continue
    edits.set(t.s, t.v === 'SINGLE' ? '@' : '')
    edits.set(toks[i + 1].s, '')
    edits.set(toks[end].s, t.v === 'SINGLE' ? '' : '#')
  }
  if (!edits.size) return text
  const typed = rewrite(text, (t) => edits.get(t.s))
  return stripPrefixes(withoutAt(typed)) === text ? typed : text
}

/**
 * The formula as it is typed: without the prefixes a file gives the newer functions, its operators and shorthands as
 * such. A function not known here keeps its prefix (as in Excel): typed without, it would be saved without.
 */
export function stripFunctionPrefixes(text: string): string {
  if (text.includes('[')) text = withAt(text)
  if (!text.includes('_xl') && !text.includes('_XL')) return text
  return withOperators(stripPrefixes(text))
}

/** `Table[[#This Row],[Qty]]` as it is typed: `Table[@Qty]` (see `withThisRow`), a name of more than letters, digits, `_` and `.` in brackets of its own */
function withAt(text: string): string {
  if (!/\[\s*#This Row\s*\]/i.test(text)) return text
  return rewrite(text, (t) => {
    if (t.t !== 'name') return undefined
    const src = text.startsWith('=') ? text.slice(t.s + 1, t.e + 1) : text.slice(t.s, t.e)
    if (/^[^[]*\[\s*#This Row\s*\]$/i.test(src)) return `${src.slice(0, src.indexOf('['))}[@]`
    const m = /^([^[]*)\[\s*\[\s*#This Row\s*\]\s*,\s*(\[(?:'.|[^'[\]])*\](?:\s*:\s*\[(?:'.|[^'[\]])*\])?)\s*\]$/i.exec(src)
    if (!m) return undefined
    const bare = /^\[([\p{L}\p{N}_.]+)\]$/u.exec(m[2])
    return `${m[1]}[@${bare ? bare[1] : m[2]}]`
  })
}

function stripPrefixes(text: string): string {
  return rewrite(text, (t) => {
    const src = text.slice(text.startsWith('=') ? t.s + 1 : t.s, text.startsWith('=') ? t.e + 1 : t.e)
    // (the names of LET and the parameters of LAMBDA have a prefix of their own)
    if (t.t === 'name' && t.sheet === undefined && /_xlpm\./i.test(src)) return src.replace(/^(\[?)_xlpm\./i, '$1')
    if (t.t !== 'func') return undefined
    if (/^_xlpm\./i.test(src)) return src.slice(6)
    const bare = src.replace(/^_xlfn\.(?:_xlws\.)?/i, '')
    return bare !== src && isNew(bare) ? bare : undefined
  })
}

/** functions computed at every change: what they read is known when they run, or what they give changes by itself */
// (what ANCHORARRAY — A1# — reads is known when its formula has spilled)
const VOLATILE = new Set(['INDIRECT', 'OFFSET', 'NOW', 'TODAY', 'RAND', 'RANDBETWEEN', 'RANDARRAY', 'ANCHORARRAY'])

/** functions whose value is of the order of the sheets */
const SHEET_ORDER = new Set(['SHEET', 'SHEETS'])

function callsAny(ast: Ast, names: Set<string>): boolean {
  switch (ast.type) {
    case 'call':
      return names.has(ast.name) || ast.args.some((a) => callsAny(a, names))
    case 'invoke':
      return callsAny(ast.fn, names) || ast.args.some((a) => callsAny(a, names))
    case 'unary':
    case 'percent':
      return callsAny(ast.arg, names)
    case 'binary':
    case 'range':
      return callsAny(ast.left, names) || callsAny(ast.right, names)
    case 'union':
      return ast.items.some((a) => callsAny(a, names))
    default:
      return false
  }
}

/** whether the formula calls a volatile function */
export const isVolatile = (ast: Ast): boolean => callsAny(ast, VOLATILE)

/** whether the formula calls a function that reads the order of the sheets */
export const readsSheetOrder = (ast: Ast): boolean => callsAny(ast, SHEET_ORDER)

function toRef(a: RefAddr): CellRef | RangeRef {
  const sheet = a.sheet === undefined ? {} : { sheet: a.sheet }
  if (a.kind === 'cell') return { ...sheet, r: a.r0, c: a.c0, absR: a.ar0, absC: a.ac0 }
  return { ...sheet, r0: a.r0, c0: a.c0, r1: a.r1, c1: a.c1 }
}

/** Every cell/range the formula reads directly (static references; INDIRECT/OFFSET targets are dynamic). */
export function references(ast: Ast): (CellRef | RangeRef)[] {
  const out: (CellRef | RangeRef)[] = []
  const walk = (n: Ast): void => {
    switch (n.type) {
      case 'ref':
        out.push(toRef(n.ref))
        break
      case 'range':
        if (n.left.type === 'ref' && n.right.type === 'ref' && sameSheet(n.left.ref.sheet, n.right.ref.sheet)) {
          const l = n.left.ref
          const r = n.right.ref
          out.push(
            toRef({ ...l, kind: 'area', r0: Math.min(l.r0, r.r0), c0: Math.min(l.c0, r.c0), r1: Math.max(l.r1, r.r1), c1: Math.max(l.c1, r.c1) }),
          )
        } else {
          walk(n.left)
          walk(n.right)
        }
        break
      case 'unary':
      case 'percent':
        walk(n.arg)
        break
      case 'binary':
        walk(n.left)
        walk(n.right)
        break
      case 'union':
        n.items.forEach(walk)
        break
      case 'call':
        n.args.forEach(walk)
        break
      case 'invoke':
        walk(n.fn)
        n.args.forEach(walk)
        break
    }
  }
  walk(ast)
  return out
}

/** The names a formula uses that are not references: defined names, tables, structured references, and the functions it calls. */
export function namesIn(ast: Ast): { name: string; sheet?: string; call: boolean }[] {
  const out: { name: string; sheet?: string; call: boolean }[] = []
  const walk = (n: Ast): void => {
    switch (n.type) {
      case 'name':
        out.push({ name: n.name, sheet: n.sheet, call: false })
        break
      case 'unary':
      case 'percent':
        walk(n.arg)
        break
      case 'binary':
      case 'range':
        walk(n.left)
        walk(n.right)
        break
      case 'union':
        n.items.forEach(walk)
        break
      case 'call':
        out.push({ name: n.name, call: true })
        n.args.forEach(walk)
        break
      case 'invoke':
        walk(n.fn)
        n.args.forEach(walk)
        break
    }
  }
  walk(ast)
  return out
}

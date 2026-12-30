/**
 * What a cell holds, and what each command does with it. A cell of the model is spread over several stores; a command
 * that moves, copies, fills, sorts, empties or writes over cells does with each what this table says. A new store is a
 * new row here, taken in `takeCell`, put in `putCell` and moved in `moveHeld`.
 *
 * | what a cell holds (store)              | copy, fill       | cut and paste | Delete  | typed over               | sort  |
 * |----------------------------------------|------------------|---------------|---------|--------------------------|-------|
 * | value, formula (`rows`, `formulas`)    | taken            | moved         | removed | replaced                 | moved |
 * | format (`rows`)                        | taken            | moved         | kept    | kept                     | moved |
 * | rich text of a shared string (`sst`)   | taken            | moved         | removed | replaced                 | moved |
 * | runs of inline text, picture placed in | taken            | moved         | removed | replaced                 | moved |
 * |   the cell (`xtra`: `is`, `c`)         |                  |               |         |                          |       |
 * | formula flags (`xtra`: `f`)            | with the formula | moved         | removed | stay with a formula      | moved |
 * | data table (`xtra`: `dt`)              | its value only   | its value     | removed | replaced                 | stays |
 * | decimal mark of its own (`xtra`:       | taken            | moved         | removed | replaced                 | moved |
 * |   `mark`), of a text file              |                  |               |         |                          |       |
 * | one-cell array mark (`arrays`)         | with the formula | moved         | removed | stays with a formula     | moved |
 * | link (`<hyperlink>`, see `follow.ts`)  | taken            | moved         | removed | kept; an address typed   | moved |
 * |                                        |                  |               |         | is, or becomes, the link |       |
 * | comment (`comments`)                   | left             | moved         | kept    | kept                     | moved |
 * | data validation (`validations`)        | left             | moved         | kept    | kept                     | moved |
 *
 * A paste and a fill replace all that the target held of the rows above them (a comment and a validation stay).
 * Comments and validations move by their own code (`moveComments`, `followValidations`, `sortComments`,
 * `sortValidations`); rows and columns inserted or deleted take everything along (`shiftSheet`, `followTail`).
 */
import { escAttr, getAttr, isNode, local, parseRaw, serialize, type RNode } from '../raw'
import { findLinks } from '../url'
import { xtraOf, type CellXtra } from './cellxtra'
import { cellsOf, MAX_SPLIT, outside, tailNow, type SectionEdit, type TailOf } from './follow'
import type { ClipHeld, LinkHeld, Range } from './types'
import { colName, MAX_COL, parseRange, T_EMPTY, T_NUM, T_SST, T_STR, type SheetData, type XlsxWorkbook } from './workbook'

// ---------------------------------------------------------------- the content of a cell besides value, format, formula

/** whether the formula of a cell is an array formula over that cell alone */
export function oneCellArray(d: SheetData, key: number): Range | undefined {
  const g = d.arrays.get(key)
  return g && g.r0 === g.r1 && g.c0 === g.c1 && !d.dynamic.has(key) ? g : undefined
}

/** what cell `key`, holding `e` and the formula `f`, takes along when it is copied, besides its link */
export function takeCell(wb: XlsxWorkbook, d: SheetData, key: number, e: [number, unknown, number] | null, f: string | undefined): ClipHeld | undefined {
  const out: ClipHeld = {}
  if (f === undefined && e?.[0] === T_SST && wb.rich.has(e[1] as number)) out.sst = e[1] as number
  if (f === undefined) {
    const x = d.xtra.size ? xtraOf(d.xtra, key, e?.[0] ?? T_EMPTY, e?.[1] ?? '') : undefined
    if (x?.c) out.c = x.c
    if (x?.is) out.is = x.is
    if (x?.mark) out.mark = x.mark
  } else {
    const flags = d.xtra.get(key)?.f
    if (flags) out.f = flags
    if (oneCellArray(d, key)) out.array = true
  }
  return Object.keys(out).length ? out : undefined
}

/** the stores a change of one cell writes besides its entry and formula */
export interface HeldChange {
  key: number
  next: [number, unknown, number] | null
  nextF?: string
  x?: { prev?: CellXtra; next?: CellXtra }
  prevA?: Range
  nextA?: Range
}

/**
 * Makes the change `ch`, which writes a copied cell over a cell of `d`, write all that the copy `held` too, and take
 * away what the target had of its own. A shared string whose text has runs stays that shared string.
 */
export function putCell(wb: XlsxWorkbook, d: SheetData, ch: HeldChange, held: ClipHeld | undefined) {
  const f = ch.nextF
  if (held?.sst !== undefined && f === undefined && ch.next?.[0] === T_STR && wb.sst[held.sst] === ch.next[1]) ch.next = [T_SST, held.sst, ch.next[2]]
  let next: CellXtra | undefined
  if (ch.next && (f !== undefined ? held?.f : held?.c || held?.is || held?.mark)) {
    next = { t: ch.next[0], v: ch.next[1] }
    if (f !== undefined) next.f = held!.f
    else {
      if (held!.c) next.c = held!.c
      if (held!.is && ch.next[0] === T_STR) next.is = held!.is
      if (held!.mark && ch.next[0] === T_NUM) next.mark = held!.mark
    }
  }
  const prev = d.xtra.get(ch.key)
  if (prev || next) ch.x = { prev, next }
  const had = oneCellArray(d, ch.key)
  if (had) ch.prevA = had
  if (held?.array && f !== undefined) {
    const r = Math.floor(ch.key / MAX_COL)
    const c = ch.key % MAX_COL
    ch.nextA = { r0: r, c0: c, r1: r, c1: c }
  }
}

/** writes the `which` side of what `ch` says of `xtra` */
export function applyXtra(d: SheetData, ch: HeldChange, which: 'prev' | 'next') {
  if (!ch.x) return
  const x = ch.x[which]
  if (x) d.xtra.set(ch.key, x)
  else d.xtra.delete(ch.key)
}

/**
 * A sort: the cells of row `r0 + i` of the columns `c0..c1` went to row `r0 + at[i]`, and what is kept beside them by
 * cell goes too. (A data table's element names its own place: it stays.)
 */
export function moveHeld(d: SheetData, range: Range, at: number[]) {
  const { r0, c0, c1 } = range
  const moved = (key: number): number | undefined => {
    const i = Math.floor(key / MAX_COL) - r0
    const c = key % MAX_COL
    return i >= 0 && i < at.length && c >= c0 && c <= c1 && at[i] !== i ? (r0 + at[i]) * MAX_COL + c : undefined
  }
  const xtra: [number, CellXtra][] = []
  for (const [key, x] of d.xtra) {
    const to = x.dt ? undefined : moved(key)
    if (to === undefined) continue
    d.xtra.delete(key)
    xtra.push([to, x])
  }
  for (const [key, x] of xtra) d.xtra.set(key, x)
  const arrays: [number, Range][] = []
  for (const [key, g] of d.arrays) {
    const to = g.r0 === g.r1 && g.c0 === g.c1 && !d.dynamic.has(key) ? moved(key) : undefined
    if (to === undefined) continue
    d.arrays.delete(key)
    const r = Math.floor(to / MAX_COL)
    arrays.push([to, { r0: r, c0: g.c0, r1: r, c1: g.c1 }])
  }
  for (const [key, g] of arrays) d.arrays.set(key, g)
}

// ---------------------------------------------------------------- what a copy carries, from a peer or a host

const XTRA_C = /^(?: (?:vm|ph)="(?:\d{1,9}|true|false)")+$/
const XTRA_F = /^(?: (?:ca|aca|bx)="(?:0|1|true|false)")+$/
/** what an inline string may hold (CT_Rst), and the attributes its elements have */
const IS_ELEMENTS = new Set('t r rPr rPh phoneticPr b i strike condense extend outline shadow u vertAlign sz color rFont family charset scheme'.split(' '))
const IS_TOKEN = /<(\/?)([A-Za-z]+)((?: (?:xml:space|val|rgb|theme|tint|indexed|auto|sb|eb|fontId|type|alignment)="[^"<>]*")*)(\/?)>|((?:[^<>&\u0000-\u0008\u000b\u000c\u000e-\u001f]|&(?:amp|lt|gt|quot|apos|#\d{1,7}|#x[0-9A-Fa-f]{1,6});)+)/y

/** whether `s` is the content of an `<is>` and nothing else: it is written into the sheet as it is */
function isRuns(s: string): boolean {
  if (s.length > 200_000) return false
  const open: string[] = []
  IS_TOKEN.lastIndex = 0
  while (IS_TOKEN.lastIndex < s.length) {
    const m = IS_TOKEN.exec(s)
    if (!m) return false
    const [, end, name, attrs, self] = m
    if (name === undefined) continue
    if (!IS_ELEMENTS.has(name)) return false
    if (end) {
      if (attrs || self || open.pop() !== name) return false
    } else if (!self) open.push(name)
  }
  return !open.length
}

export const text = (v: unknown): string | undefined => (typeof v === 'string' && v.length <= 8192 && !/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(v) ? v : undefined)

/** a link as a peer says it (null: none, or nothing a sheet can hold) */
export function readLink(v: unknown): LinkHeld | null {
  if (!v || typeof v !== 'object') return null
  const x = v as Record<string, unknown>
  const out: LinkHeld = {}
  const to = text(x.to)
  if (to && !/^\s*(?:javascript|vbscript|data):/i.test(to)) out.to = to
  for (const k of ['at', 'tip', 'show'] as const) {
    const s = text(x[k])
    if (s !== undefined) out[k] = s
  }
  return out.to !== undefined || out.at !== undefined ? out : null
}

/** what a copied cell says it holds (`ClipCell`), checked: cells of a paste may come from anywhere */
export function readHeld(v: unknown): ClipHeld | undefined {
  if (!v || typeof v !== 'object') return undefined
  const x = v as Record<string, unknown>
  const out: ClipHeld = {}
  if (Number.isInteger(x.sst) && (x.sst as number) >= 0) out.sst = x.sst as number
  if (typeof x.c === 'string' && XTRA_C.test(x.c)) out.c = x.c
  if (typeof x.f === 'string' && XTRA_F.test(x.f)) out.f = x.f
  if (typeof x.is === 'string' && isRuns(x.is)) out.is = x.is
  if (x.mark === '.' || x.mark === ',') out.mark = x.mark
  if (x.array === true) out.array = true
  const link = readLink(x.link)
  if (link) out.link = link
  return out
}

/** `CellXtra` as a record of a change says it (undefined: none) */
export function readXtra(v: unknown): CellXtra | undefined {
  if (!v || typeof v !== 'object') return undefined
  const x = v as CellXtra
  const held = readHeld(x)
  const dt = x.dt && typeof x.dt === 'object' && Object.entries(x.dt).every(([k, s]) => /^(?:dt2D|dtr|r1|r2|ref|ca|aca|bx|del1|del2|t)$/.test(k) && text(s) !== undefined) ? { ...x.dt } : undefined
  return { t: Number(x.t), v: x.v, ...(held?.c ? { c: held.c } : {}), ...(held?.f ? { f: held.f } : {}), ...(held?.is ? { is: held.is } : {}), ...(held?.mark ? { mark: held.mark } : {}), ...(dt ? { dt } : {}) }
}

// ---------------------------------------------------------------- links

/** the address `input` is, when what is typed is one address and nothing else */
export function typedAddress(input: string): string | undefined {
  const t = (input.startsWith("'") ? input.slice(1) : input).trim()
  if (!t || t.startsWith('=')) return undefined
  const [l] = findLinks(t, 1)
  return l && l.start === 0 && l.end === t.length ? l.href : undefined
}

/** a `<hyperlink>` of a sheet: its element, and the cells it is on */
interface Placed {
  node: RNode
  /** its place among the entries */
  i: number
  range?: Range
}

/** the links of a sheet as they are now (what follows its rows, with the changes made since) */
export class SheetLinks {
  private entries: Placed[]
  private single = new Map<number, Placed>()
  /** the links on more than one cell, by their first row */
  private ranged: Placed[] = []
  /** a tree over `ranged`: of the entries under each node, the last row one reaches */
  private reach: number[] = []

  constructor(tail: TailOf) {
    const nodes = tailNow(tail) ?? []
    const list = nodes.filter((n): n is RNode => isNode(n) && local(n.q) === 'hyperlinks').flatMap((n) => n.c.filter(isNode))
    this.entries = list.map((node, i) => {
      const g = parseRange((getAttr(node, 'ref') ?? '').trim().split(/\s+/)[0])
      return { node, i, ...(g && g.r0 >= 0 && g.c0 >= 0 && g.r1 >= g.r0 && g.c1 >= g.c0 ? { range: g } : {}) }
    })
    for (const e of this.entries) {
      const g = e.range
      if (!g) continue
      // (of two on a cell the later one is its link, as `linksAt` has it)
      if (g.r0 === g.r1 && g.c0 === g.c1) this.single.set(g.r0 * MAX_COL + g.c0, e)
      else this.ranged.push(e)
    }
    this.ranged.sort((a, b) => a.range!.r0 - b.range!.r0 || a.i - b.i)
    const fill = (node: number, lo: number, hi: number): number => {
      if (lo === hi) return (this.reach[node] = this.ranged[lo].range!.r1)
      const mid = (lo + hi) >> 1
      return (this.reach[node] = Math.max(fill(2 * node, lo, mid), fill(2 * node + 1, mid + 1, hi)))
    }
    if (this.ranged.length) fill(1, 0, this.ranged.length - 1)
  }

  /** the ranges of the links over more cells than a link is split into */
  large(): Range[] {
    return this.ranged.map((e) => e.range!).filter((g) => (g.r1 - g.r0 + 1) * (g.c1 - g.c0 + 1) > MAX_SPLIT)
  }

  /** calls `found` with each ranged link on cell (r, c) */
  private over(r: number, c: number, found: (e: Placed) => void) {
    const walk = (node: number, lo: number, hi: number) => {
      if (this.reach[node] < r || this.ranged[lo].range!.r0 > r) return
      if (lo === hi) {
        const g = this.ranged[lo].range!
        if (c >= g.c0 && c <= g.c1) found(this.ranged[lo])
        return
      }
      const mid = (lo + hi) >> 1
      walk(2 * node, lo, mid)
      walk(2 * node + 1, mid + 1, hi)
    }
    if (this.ranged.length) walk(1, 0, this.ranged.length - 1)
  }

  /** the element of the link of cell `key` */
  at(key: number): RNode | undefined {
    let found = this.single.get(key)
    this.over(Math.floor(key / MAX_COL), key % MAX_COL, (e) => {
      if (!found || e.i > found.i) found = e
    })
    return found?.node
  }

  /** the cells with a link among `areas`; more than `max` throws */
  within(areas: Range[], max: number): number[] {
    const out = new Set<number>()
    const inside = (r: number, c: number) => areas.some((a) => r >= a.r0 && r <= a.r1 && c >= a.c0 && c <= a.c1)
    for (const [key] of this.single) if (inside(Math.floor(key / MAX_COL), key % MAX_COL)) out.add(key)
    for (const { range: g } of this.ranged) {
      for (const a of areas) {
        const [r0, r1, c0, c1] = [Math.max(g!.r0, a.r0), Math.min(g!.r1, a.r1), Math.max(g!.c0, a.c0), Math.min(g!.c1, a.c1)]
        if (r1 < r0 || c1 < c0) continue
        if (out.size + (r1 - r0 + 1) * (c1 - c0 + 1) > max) throw new Error(`Too many linked cells to change at once (over ${max.toLocaleString()})`)
        for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) out.add(r * MAX_COL + c)
      }
    }
    return [...out]
  }

  /** how many links the sheet has: entries, of which one may be on many cells */
  get size(): number {
    return this.entries.length
  }

  /** the ranged entries that reach cells of `keys`, with those cells */
  private cut(keys: Iterable<number>): Map<Placed, number[]> {
    const cuts = new Map<Placed, number[]>()
    for (const key of keys)
      this.over(Math.floor(key / MAX_COL), key % MAX_COL, (e) => {
        const had = cuts.get(e)
        if (had) had.push(key)
        else cuts.set(e, [key])
      })
    return cuts
  }

  /** what is left of an entry over `g` whose `cells` get others: each cell on its own; of one over more than a sheet keeps, the rectangles */
  private left(g: Range, cells: number[], sets: { has(key: number): boolean }): Range[] {
    const all = cellsOf(g)
    return all ? all.filter((x) => !sets.has(x.r0 * MAX_COL + x.c0)) : blocks(cells).reduce((left, block) => left.flatMap((p) => outside(p, block)), [g])
  }

  /** how many links the sheet has once `edit` gave the cells of `sets` theirs (null: none) */
  sizeWith(sets: Map<number, unknown>): number {
    let n = this.entries.length
    for (const { range: g } of this.entries) if (g && g.r0 === g.r1 && g.c0 === g.c1 && sets.has(g.r0 * MAX_COL + g.c0)) n--
    for (const link of sets.values()) if (link) n++
    if (this.ranged.length) for (const [e, cells] of this.cut([...sets.keys()].sort((a, b) => a - b))) n += this.left(e.range!, cells, sets).length - 1
    return n
  }

  /**
   * The change of `<hyperlinks>` that gives each cell of `sets` the link it says (null: none; `rel`: the attribute
   * naming its relationship). A link over more cells than those is split into the others (see `cellsOf`). Each cell gets an element of its own: what moves cells (a sort, a move) takes an element whole, or leaves it.
   * Undefined: nothing changes.
   */
  edit(sets: Map<number, { link: LinkHeld; rel: string } | null>, path: string, prefix: string): SectionEdit | undefined {
    const changes: SectionEdit['changes'] = []
    const keys = [...sets.keys()].sort((a, b) => a - b)
    const cuts = this.cut(keys)
    this.entries.forEach((e) => {
      const { i, range: g } = e
      if (!g) return
      let pieces: Range[]
      if (g.r0 === g.r1 && g.c0 === g.c1) {
        if (!sets.has(g.r0 * MAX_COL + g.c0)) return
        pieces = []
      } else {
        const cells = cuts.get(e)
        if (!cells) return
        pieces = this.left(g, cells, sets)
      }
      // (an id of the element is one element's)
      const a = (p: Range, k: number) => (k ? e.node.a.replace(/\sxr:uid\s*=\s*("[^"]*"|'[^']*')/, '') : e.node.a).replace(/(\sref\s*=\s*)("[^"]*"|'[^']*')/, `$1"${refOf(p)}"`)
      changes.push([i, serialize([e.node]), pieces.map((p, k) => serialize([{ ...e.node, a: a(p, k) }]))])
    })
    const made: string[] = []
    for (const key of keys) {
      const set = sets.get(key)
      if (!set) continue
      const r = Math.floor(key / MAX_COL)
      const c = key % MAX_COL
      made.push(linkXml({ r0: r, c0: c, r1: r, c1: c }, set.link, prefix, set.rel))
    }
    if (made.length) changes.push([-1, '', made])
    return changes.length ? { path, name: 'hyperlinks', prefix, changes } : undefined
  }
}

const refOf = (g: Range) => `${colName(g.c0)}${g.r0 + 1}${g.r1 > g.r0 || g.c1 > g.c0 ? `:${colName(g.c1)}${g.r1 + 1}` : ''}`

/** cells (in order) as blocks: runs of columns of a row, those of rows that follow each other joined */
function blocks(keys: number[]): Range[] {
  const out: Range[] = []
  const open = new Map<string, Range>()
  for (let i = 0; i < keys.length; ) {
    let j = i
    while (j + 1 < keys.length && keys[j + 1] === keys[j] + 1 && keys[j + 1] % MAX_COL) j++
    const r = Math.floor(keys[i] / MAX_COL)
    const c0 = keys[i] % MAX_COL
    const c1 = keys[j] % MAX_COL
    const had = open.get(`${c0},${c1}`)
    if (had && had.r1 === r - 1) had.r1 = r
    else {
      const g = { r0: r, c0, r1: r, c1 }
      open.set(`${c0},${c1}`, g)
      out.push(g)
    }
    i = j + 1
  }
  return out
}

/** the `<hyperlink>` on `range` that says `link`; `rel`: the attribute naming its relationship, if it has one */
function linkXml(range: Range, link: LinkHeld, prefix: string, rel: string): string {
  const attr = (name: string, v: string | undefined) => (v === undefined ? '' : ` ${name}="${escAttr(v)}"`)
  const xml = `<${prefix}hyperlink ref="${refOf(range)}"${rel}${attr('location', link.at)}${attr('tooltip', link.tip)}${attr('display', link.show)}/>`
  // (as the entries of the section are written and matched: see `replay`)
  return serialize(parseRaw(xml))
}

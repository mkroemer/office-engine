import type { Block, Paragraph } from '../../core/docx/types'
import { normalize, plen, sliceRuns, textDiff, type RRun } from '../edit/rich'
import { idsOf, linesOf, sameBlock } from './tables'

/**
 * Whose each character is, for the undo and redo of steps over whole blocks (a deletion across a table or a section
 * break, a table put in) while others edit too. Every character of the paragraphs such a step has gets a number, and keeps
 * it wherever a join, a split, an undo takes it. The start of a paragraph and a table have their ids. A step is then what
 * it took out and what it put in: done again it takes out what is there of the one, taken back it brings back what it took
 * out last, and what others did in between stays, without a guess by what the text reads like.
 */

/** the numbers `id` … `id + n - 1`, of `n` characters in a row (the page break between two parts of a paragraph is one) */
export interface Span {
  id: number
  n: number
}
type Spans = Map<number, Span[]>

/** some characters, paragraph starts and tables (see `idsOf`) */
export interface Items {
  chars: Span[]
  units: string[]
}

/** a step: what it took out and put in, what it knew of (all there was before and after it), and what its last run took out */
export interface Step {
  took: Items
  put: Items
  known: Items
  out: Items
  sides: { before: Spans; after: Spans }
  /** the order it all stood in, before the step and after it */
  order: (Span | string)[]
}

/** a paragraph with all its parts, or another block */
interface Unit {
  key: string
  blocks: Block[]
  pid?: number
}

const len = (spans: Span[]) => spans.reduce((n, s) => n + s.n, 0)

function push(spans: Span[], id: number, n: number) {
  const last = spans[spans.length - 1]
  if (last && last.id + last.n === id) spans[spans.length - 1] = { id: last.id, n: last.n + n }
  else if (n) spans.push({ id, n })
}

function unitsOf(blocks: Block[]): Unit[] {
  const out: Unit[] = []
  blocks.forEach((b, i) => {
    const last = out[out.length - 1]
    if (b.t === 'p' && b.pid !== undefined && last?.pid === b.pid) return last.blocks.push(b)
    out.push({ key: idsOf(b)[0] ?? `?${i}`, blocks: [b], ...(b.t === 'p' ? { pid: b.pid } : {}) })
  })
  return out
}

/** the numbers from here on are of characters put in while the paragraph was followed */
const TYPED = 2 ** 40
/** the most characters of deleted text kept, to know it again when its deletion is taken back */
const KEPT = 100_000

interface Gone {
  pid: number
  /** this editor's, else another's */
  mine: boolean
  /** of a step that knows itself what it took out: only another who brings back the whole paragraph may bring this back */
  own: boolean
  text: string
  ids: Span[]
}

export class Trace {
  private next = 1
  private nextTyped = TYPED
  private now: Spans = new Map()
  /** what edits took out of the paragraphs, the last one last */
  private gone: Gone[] = []

  /** there are steps to follow the characters for */
  on = false

  clear() {
    this.on = false
    this.now.clear()
    this.gone = []
  }

  private fresh(n: number): Span[] {
    this.next += n
    return n ? [{ id: this.next - n, n }] : []
  }

  private typed(n: number): Span[] {
    this.nextTyped += n
    return n ? [{ id: this.nextTyped - n, n }] : []
  }

  peek(pid: number | undefined): Span[] {
    return this.now.get(pid!) ?? []
  }

  /** the numbers of the characters of `blocks`, which stand in the document (new ones for a paragraph not followed yet) */
  of(blocks: Block[]): Spans {
    this.on = true
    const out: Spans = new Map()
    for (const u of unitsOf(blocks)) {
      if (u.pid === undefined) continue
      const n = linesOf(u.blocks).length
      let ids = this.now.get(u.pid)
      if (!ids || len(ids) !== n) this.now.set(u.pid, (ids = this.fresh(n)))
      out.set(u.pid, ids)
    }
    return out
  }

  /** a step put these there */
  set(ids: Spans) {
    // (a guess of `back` may have had some of them elsewhere: each is in one place)
    const put = all([...ids.values()].flat())
    const cuts = cutter([put])
    for (const [pid, spans] of this.now) if (!ids.has(pid) && spans.some((s) => has(put, s))) this.now.set(pid, cuts(spans).flatMap((s) => (has(put, s) ? this.fresh(s.n) : [s])))
    this.gone = this.gone.flatMap((g) => {
      if (!g.ids.some((s) => has(put, s))) return [g]
      const rest: Gone = { ...g, text: '', ids: [] }
      let at = 0
      for (const s of cuts(g.ids)) {
        if (!has(put, s)) (push(rest.ids, s.id, s.n), (rest.text += g.text.slice(at, at + s.n)))
        at += s.n
      }
      return rest.text ? [rest] : []
    })
    for (const [pid, spans] of ids) this.now.set(pid, spans)
  }

  /** a step made now, once `changed` was told of it: `was` is what `of` gave for `before` */
  step(before: Block[], was: Spans, after: Block[]): Step {
    const [a, b] = [items(before, was), items(after, this.of(after))]
    const took = minus(a, b)
    return { took, put: minus(b, a), known: { chars: all([...a.chars, ...b.chars]), units: [...a.units, ...b.units] }, out: took, sides: { before: was, after: this.of(after) }, order: [...inOrder(before, was), ...inOrder(after, this.of(after))] }
  }

  /** an edit put `next` in the place of `before` in the document (`own`: a step that knows itself what it takes out) */
  changed(before: Block[], next: Block[], mine: boolean, own = false) {
    const [was, now] = [unitsOf(before), unitsOf(next)]
    if (!this.on) return
    // (what is the same at both ends, of a look given to many, is left out)
    const alike = (a: Unit | undefined, b: Unit | undefined) => !!a && !!b && a.key === b.key && linesOf(a.blocks) === linesOf(b.blocks)
    while (alike(was[0], now[0])) (was.shift(), now.shift())
    while (alike(was[was.length - 1], now[now.length - 1])) (was.pop(), now.pop())
    if (![...was, ...now].some((u) => this.now.has(u.pid!) || this.gone.some((g) => g.pid === u.pid))) return
    const old = this.of(was.flatMap((u) => u.blocks))
    // (typing: only at one place of one paragraph)
    const pid = was.length === 1 && now.length === 1 && was[0].key === now[0].key ? was[0].pid : undefined
    if (pid !== undefined) {
      const [a, b] = [linesOf(was[0].blocks), linesOf(now[0].blocks)]
      const d = textDiff(a, b)!
      if (!d.del || !d.ins) {
        const ids = old.get(pid)!
        const put = d.ins ? (this.back(b.slice(d.at, d.at + d.ins), pid, mine) ?? this.typed(d.ins)) : []
        const spans: Span[] = []
        for (const s of [...cut(ids, 0, d.at), ...put, ...cut(ids, d.at + d.del, a.length)]) push(spans, s.id, s.n)
        this.now.set(pid, spans)
        return this.went(d.del ? [{ pid, mine, own, text: a.slice(d.at, d.at + d.del), ids: cut(ids, d.at, d.del) }] : [])
      }
    }
    // in both: the characters and the blocks, one after the other
    const flat = (units: Unit[]) => {
      const toks: string[] = []
      const of: number[] = []
      for (const u of units) {
        toks.push(u.key)
        of.push(-1)
        if (u.pid === undefined) continue
        for (const c of linesOf(u.blocks).split('')) (toks.push(c), of.push(u.pid))
      }
      return { toks, of }
    }
    const [v, w] = [flat(was), flat(now)]
    const from: number[] = []
    for (const u of was) {
      from.push(0)
      for (const s of (u.pid === undefined ? undefined : old.get(u.pid)) ?? []) for (let i = 0; i < s.n; i++) from.push(s.id + i)
    }
    const to = new Array<number>(w.toks.length).fill(0)
    const kept = new Array<boolean>(v.toks.length).fill(false)
    align(v.toks, w.toks, (i, j) => {
      to[j] = from[i]
      kept[i] = true
    })
    // what went, by the paragraph it was in
    const went: Gone[] = []
    v.toks.forEach((c, i) => {
      if (kept[i] || !from[i]) return
      let g = went[went.length - 1]
      if (g?.pid !== v.of[i]) went.push((g = { pid: v.of[i], mine, own, text: '', ids: [] }))
      g.text += c
      push(g.ids, from[i], 1)
    })
    // what came: text that went before, else new
    const typed = went.length < 2 && was.length === now.length && was.every((u, i) => u.key === now[i].key) && v.toks.every((_, i) => kept[i] || v.of[i] === went[0].pid)
    const there = new Set(was.map((u) => u.pid))
    for (let j = 0; j < to.length; ) {
      if (to[j] || w.of[j] < 0) {
        j++
        continue
      }
      let k = j
      while (k < to.length && !to[k] && w.of[k] === w.of[j]) k++
      const ids = this.back(w.toks.slice(j, k).join(''), w.of[j], mine, typed ? undefined : went, !there.has(w.of[j])) ?? this.typed(k - j)
      for (const s of ids) for (let i = 0; i < s.n; i++) to[j++] = s.id + i
    }
    for (const u of was) if (u.pid !== undefined) this.now.delete(u.pid)
    for (const u of now) if (u.pid !== undefined) this.now.set(u.pid, [])
    w.of.forEach((pid, j) => pid >= 0 && push(this.now.get(pid)!, to[j], 1))
    this.went(went.filter((g) => g.text))
  }

  private went(gone: Gone[]) {
    this.gone.push(...gone)
    let size = 0
    let i = this.gone.length
    while (i > 0 && (size += this.gone[i - 1].text.length) <= KEPT) i--
    this.gone.splice(0, i)
  }

  /**
   * the characters `text`, put in paragraph `pid`, when they are not new: text the same editor took out of it before, or,
   * where an edit changed more than one paragraph, pieces of what it took out there (`went`) and of what went before
   */
  private back(text: string, pid: number, mine: boolean, went?: Gone[], whole = false): Span[] | undefined {
    const k = whole ? this.gone.findIndex((g) => g.own && g.pid === pid && g.text === text) : -1
    if (k >= 0) return this.gone.splice(k, 1)[0].ids
    const from = this.gone.filter((g) => !g.own && g.mine === mine && (went || (g.pid === pid && g.text === text)))
    if (went) from.push(...went)
    const all = from.map((g) => g.text).join('\0')
    const found: [number, number][] = []
    for (let j = 0; j < text.length; ) {
      // the longest piece from here on
      let [lo, hi] = [0, text.length - j]
      while (lo < hi) {
        const m = (lo + hi + 1) >> 1
        if (all.includes(text.slice(j, j + m))) lo = m
        else hi = m - 1
      }
      if (!lo || found.length === PIECES) return went && this.moved(text, went)
      found.push([all.lastIndexOf(text.slice(j, j + lo)), lo])
      j += lo
    }
    const order = found.map((_, k) => k).sort((x, y) => found[y][0] - found[x][0])
    if (order.some((k, i) => i && found[k][0] + found[k][1] > found[order[i - 1]][0])) return undefined
    // (each only once: taken out of where it was found, the last first)
    const pieces: Span[][] = []
    let i = from.length - 1
    let start = all.length - (from[i]?.text.length ?? 0)
    for (const k of order) {
      const [at, n] = found[k]
      while (start > at) start -= from[--i].text.length + 1
      const g = from[i]
      const a = at - start
      pieces[k] = cut(g.ids, a, n)
      g.ids = [...cut(g.ids, 0, a), ...cut(g.ids, a + n, g.text.length)]
      g.text = g.text.slice(0, a) + g.text.slice(a + n)
    }
    this.gone = this.gone.filter((g) => g.text)
    return pieces.flat()
  }

  /** the characters `text` that begin or end with all that went from another paragraph (what is before or after it is new) */
  private moved(text: string, went: Gone[]): Span[] | undefined {
    for (const g of went) {
      const n = text.length - g.text.length
      const at = !g.text ? -1 : text.endsWith(g.text) ? n : text.startsWith(g.text) ? 0 : -1
      if (at < 0) continue
      const ids = [...this.typed(at), ...g.ids, ...this.typed(n - at)]
      Object.assign(g, { text: '', ids: [] })
      return ids
    }
    return undefined
  }
}

/** the most pieces a text is taken to be put together of */
const PIECES = 6

/** the characters [a, a + n) of `spans` */
function cut(spans: Span[], a: number, n: number): Span[] {
  const out: Span[] = []
  for (const s of spans) {
    const [x, y] = [Math.max(a, 0), Math.min(a + n, s.n)]
    if (x < y) out.push({ id: s.id + x, n: y - x })
    a -= s.n
  }
  return out
}

/**
 * Tells which of `a` are still in `b`: all but one range replaced by another, or what is left between the blocks both
 * have there. Of two that both changed, one has to be the other without some of its characters: else it was replaced.
 */
function align(a: string[], b: string[], same: (i: number, j: number) => void) {
  const part = (a0: number, a1: number, b0: number, b1: number, blocks: boolean) => {
    while (a0 < a1 && b0 < b1 && a[a0] === b[b0]) same(a0++, b0++)
    while (a0 < a1 && b0 < b1 && a[a1 - 1] === b[b1 - 1]) same(--a1, --b1)
    if (a0 === a1 || b0 === b1) return
    if (blocks) {
      const at = new Map<string, number>()
      for (let i = a0; i < a1; i++) if (a[i].length > 1) at.set(a[i], i)
      let [i, j] = [a0, b0]
      for (let k = b0; k < b1; k++) {
        const x = b[k].length > 1 ? at.get(b[k]) : undefined
        if (x === undefined || x < i) continue
        part(i, x, j, k, false)
        same(x, k)
        ;[i, j] = [x + 1, k + 1]
      }
      return part(i, a1, j, b1, false)
    }
    const less = (x: string[], x0: number, x1: number, y: string[], y0: number, y1: number, hit: (i: number, j: number) => void) => {
      const at: number[] = []
      for (let i = x0, j = y0; i < x1; i++, j++) {
        while (j < y1 && y[j] !== x[i]) j++
        if (j >= y1) return false
        at.push(j)
      }
      at.forEach((j, i) => hit(x0 + i, j))
      return true
    }
    if (!less(b, b0, b1, a, a0, a1, (j, i) => same(i, j))) less(a, a0, a1, b, b0, b1, same)
  }
  part(0, a.length, 0, b.length, true)
}

function items(blocks: Block[], ids: Spans): Items {
  const units = unitsOf(blocks)
  return { chars: units.flatMap((u) => (u.pid === undefined ? [] : (ids.get(u.pid) ?? []))), units: blocks.flatMap(idsOf) }
}

const inOrder = (blocks: Block[], ids: Spans): (Span | string)[] => unitsOf(blocks).flatMap((u) => [u.key, ...(u.pid === undefined ? [] : (ids.get(u.pid) ?? []))])

/** `spans` cut wherever one of `by` begins or ends: each is then all in one of them, or not at all */
function cutter(by: Span[][]) {
  const ends = [...new Set(by.flatMap((l) => l.flatMap((s) => [s.id, s.id + s.n])))].sort((a, b) => a - b)
  return (spans: Span[]): Span[] =>
    spans.flatMap((s) => {
      let [lo, hi] = [0, ends.length]
      while (lo < hi) {
        const m = (lo + hi) >> 1
        if (ends[m] <= s.id) lo = m + 1
        else hi = m
      }
      const out: Span[] = []
      let id = s.id
      for (; lo < ends.length && ends[lo] < s.id + s.n; lo++) {
        out.push({ id, n: ends[lo] - id })
        id = ends[lo]
      }
      return [...out, { id, n: s.id + s.n - id }]
    })
}

/** the numbers of `spans`, each once and in order */
function all(spans: Span[]): Span[] {
  const out: Span[] = []
  for (const { id, n } of [...spans].sort((x, y) => x.id - y.id)) {
    const last = out[out.length - 1]
    if (last && id <= last.id + last.n) last.n = Math.max(last.n, id + n - last.id)
    else out.push({ id, n })
  }
  return out
}

/** whether one of the numbers of `s` is in `spans`, which `all` made */
function has(spans: Span[], s: Span): boolean {
  let [lo, hi] = [0, spans.length]
  while (lo < hi) {
    const m = (lo + hi) >> 1
    if (spans[m].id + spans[m].n <= s.id) lo = m + 1
    else hi = m
  }
  return lo < spans.length && spans[lo].id < s.id + s.n
}

function minus(a: Items, b: Items): Items {
  const atoms = cutter([a.chars, b.chars])
  const there = new Set<string | number>([...atoms(b.chars).map((s) => s.id), ...b.units])
  return { chars: atoms(a.chars).filter((s) => !there.has(s.id)), units: a.units.filter((u) => !there.has(u)) }
}

/** characters in a row, or a block (the start of a paragraph): where it is (`live`: in the document, else in what the step has) */
interface Item {
  id: number | string
  n: number
  unit: Unit
  at: number
  live: boolean
}
type Same = (put: Block, now: Block) => boolean

const text = (x: Item | undefined) => typeof x?.id === 'number'
const samePara = (a: Block | undefined, b: Block | undefined) => a?.t === 'p' && b?.t === 'p' && sameBlock(a, b)

/**
 * Takes a step back, or makes it again. `side`: what its entry has for that, `to`; `was`, the other side, is what its last
 * run left. The blocks [from, from + count) of the document become `next`. Nothing: none of what the step knew is left, or
 * a table of another's stands in it.
 */
export function rerun(
  step: Step,
  side: 'before' | 'after',
  to: Block[],
  was: Block[],
  doc: Block[],
  trace: Trace,
  same: Same,
): { from: number; count: number; next: Block[]; ids: Spans; step: Step } | undefined {
  const [toIds, wasIds] = side === 'before' ? [step.sides.before, step.sides.after] : [step.sides.after, step.sides.before]
  // all of it as the last run left it: as it was before that
  const i = doc.findIndex((b) => sameBlock(b, was[0]))
  if (i >= 0 && was.every((b, k) => doc[i + k] && sameBlock(b, doc[i + k]) && (b.t !== 'p' || same(b, doc[i + k]))) && !samePara(was[was.length - 1], doc[i + was.length]))
    return { from: i, count: was.length, next: to.map((b) => (b.t === 'p' ? b : (doc.find((x) => sameBlock(x, b)) ?? b))), ids: toIds, step: { ...step, out: minus(items(was, wasIds), items(to, toIds)) } }
  // where it is now: from the first block that has something of it to the last
  const units = new Set(step.known.units)
  const holds = (b: Block) => idsOf(b).some((id) => units.has(id)) || (b.t === 'p' && trace.peek(b.pid).some((s) => has(step.known.chars, s)))
  let from = doc.findIndex(holds)
  if (from < 0) return undefined
  let end = doc.length
  while (!holds(doc[end - 1])) end--
  while (samePara(doc[from - 1], doc[from])) from--
  while (samePara(doc[end], doc[end - 1])) end++
  const now = doc.slice(from, end)
  if (now.some((b) => b.t !== 'p' && !holds(b))) return undefined
  const nowIds = trace.of(now)
  const kill = side === 'before' ? step.put : step.took
  const atoms = cutter([items(to, toIds), items(was, wasIds), items(now, nowIds), step.known, kill, step.out].map((x) => x.chars))
  const setOf = (x: Items) => new Set<string | number>([...atoms(x.chars).map((s) => s.id), ...x.units])
  const [dies, comes, known] = [kill, step.out, step.known].map(setOf)
  const list = (blocks: Block[], ids: Spans, live: boolean): Item[] =>
    unitsOf(blocks).flatMap((unit) => {
      let at = 0
      const chars = unit.pid === undefined ? [] : atoms(ids.get(unit.pid) ?? [])
      // (a table has two ids)
      return [{ id: idsOf(unit.blocks[0]).find((id) => known.has(id)) ?? unit.key, n: 0, unit, at, live }, ...chars.map((s) => ({ id: s.id, n: s.n, unit, at: (at += s.n) - s.n, live }))]
    })
  const present = list(now, nowIds, true)
  // what of it is there, or comes back (not a paragraph that is in a table's cell now), as it stands in `to`: of what
  // others put in, that which still is where the last run left it
  const at = new Map(present.map((x) => [x.id, x]))
  const cells = new Set(doc.flatMap((b) => (b.t === 'tbl' ? inCells(b) : [])))
  const left = new Map(list(was, wasIds, false).map((x) => [x.id, x.unit.key]))
  const order = list(to, toIds, false).flatMap((x) => {
    const y = at.get(x.id)
    if (!y) return comes.has(x.id) && !cells.has(x.unit.pid) ? [x] : []
    return !dies.has(x.id) && (known.has(x.id) || left.get(x.id) === y.unit.key) ? [y] : []
  })
  // what another took out and has brought back since: where it stood when the step was made
  const placed = new Set(order.map((x) => x.id))
  const more = new Map<number | string | undefined, Item[]>()
  let before: number | string | undefined
  for (const id of step.order.flatMap((x): (number | string)[] => (typeof x === 'string' ? [x] : atoms([x]).map((s) => s.id)))) {
    const x = placed.has(id) || dies.has(id) ? undefined : at.get(id)
    if (x) (add(more, before, x), placed.add(id))
    else if (placed.has(id)) before = id
  }
  const own = [...(more.get(undefined) ?? []), ...order.flatMap((x) => [x, ...(more.get(x.id) ?? [])])]
  const lines = paragraphs(arrange(own, present, known, dies, side))
  // a section break and a table need a paragraph after them (not a break at the end of the document): one that would go stays
  const spare = present.filter((x) => typeof x.id === 'string' && x.unit.pid !== undefined && !lines.some((y) => y.head.unit.pid === x.unit.pid))
  for (let i = 0; spare.length && i < lines.length; i++) {
    const { unit } = lines[i].head
    const next = i + 1 < lines.length ? lines[i + 1].head.unit.blocks[0] : doc[end]
    if (unit.pid !== undefined || (next ? next.t !== 'sect' : unit.blocks[0].t === 'sect')) continue
    const k = spare.findIndex((x) => present.indexOf(x) > present.indexOf(lines[i].head))
    if (k >= 0) lines.splice(i + 1, 0, { head: spare.splice(k, 1)[0], text: [] })
  }
  const [put, back] = [was, to].map((l) => new Map(unitsOf(l).map((u) => [u.key, u.blocks])))
  /** nobody edited the paragraph since the last run */
  const untouched = (u: Unit) => {
    const p = put.get(u.key)
    return !!p && p.length === u.blocks.length && p.every((b, i) => same(b, u.blocks[i]))
  }
  const ids: Spans = new Map()
  const next = lines.flatMap(({ head: { unit, live }, text }): Block[] => {
    if (unit.pid === undefined) return unit.blocks
    const spans: Span[] = []
    for (const x of text) push(spans, x.id as number, x.n)
    ids.set(unit.pid, spans)
    // (as it is in the entry, or in the document: the very block)
    const old = back.get(unit.key)
    const mine = !live || untouched(unit)
    if (old && mine && isSame(spans, toIds.get(unit.pid) ?? []) && text.every((x) => !x.live || untouched(x.unit))) return old
    if (live && text.every((x) => x.live) && isSame(spans, nowIds.get(unit.pid) ?? [])) return unit.blocks
    return build(mine && old ? old : unit.blocks, old, text)
  })
  const kept = new Set(lines.map((x) => x.head.id))
  const gone = present.filter((x) => dies.has(x.id) && !kept.has(x.id))
  const out: Items = { chars: gone.flatMap((x) => (typeof x.id === 'number' ? [{ id: x.id, n: x.n }] : [])), units: gone.flatMap((x) => (typeof x.id === 'string' ? idsOf(x.unit.blocks[0]) : [])) }
  return { from, count: end - from, next, ids, step: { ...step, out, sides: side === 'before' ? { before: ids, after: nowIds } : { before: nowIds, after: ids } } }
}

function add<K>(to: Map<K, Item[]>, k: K, x: Item) {
  const l = to.get(k)
  if (l) l.push(x)
  else to.set(k, [x])
}

/** `all` that stays of a step and comes back, with what of `present` others put in between */
function arrange(all: Item[], present: Item[], known: Set<number | string>, dies: Set<number | string>, side: 'before' | 'after'): Item[] {
  const lines: Item[][] = []
  for (const x of present) text(x) ? lines[lines.length - 1].push(x) : lines.push([x])
  // a paragraph that goes: what others put in it, or joined to it, stays there (taken back, only when none of its own text
  // does: else the step had split it off)
  const leaves = new Set<Item>()
  for (const [head, ...line] of lines) {
    const put = line.filter((x) => !known.has(x.id))
    if (head.unit.pid === undefined || !dies.has(head.id) || !put.length || (side === 'before' && line.some((x) => known.has(x.id) && !dies.has(x.id)))) continue
    for (const x of [head, ...put]) leaves.add(x)
  }
  const own = all.filter((x) => !leaves.has(x))
  const ours = new Set(own.map((x) => x.id))
  const home = new Map<Item, Item>()
  own.reduce<Item | undefined>((head, x) => (text(x) ? (head && home.set(x, head), head) : x), undefined)
  // what others typed stays after what it follows. What they joined to the step's text goes on following all that comes back
  const typed = new Map<Item | undefined, Item[]>()
  const joined = new Map<Item | undefined, Item[]>()
  const apart: { list: Item[]; after?: Item }[] = []
  let after: Item | undefined
  for (const line of lines) {
    const [head] = line
    const last = line.map((x) => ours.has(x.id)).lastIndexOf(true)
    // (made again, the step's own text that goes to another paragraph takes nothing along that they typed)
    let near = after
    let join = false
    line.forEach((x, k) => {
      if (ours.has(x.id)) {
        after = x
        if (side === 'before' || x === head || !ours.has(head.id) || home.get(x) === head) near = x
      } else if (!dies.has(x.id) && !leaves.has(x)) {
        join ||= k > last && text(x) && !known.has(x.id) && (x.id as number) < TYPED
        if (join) add(joined, after, x)
        else add(typed, near, x)
      }
    })
    if (leaves.has(head)) apart.push({ list: line.filter((x) => leaves.has(x)), after })
  }
  const seq: Item[] = [...(typed.get(undefined) ?? [])]
  let split: Item[] = []
  let late = joined.get(undefined) ?? []
  own.forEach((x, i) => {
    const [next, put] = [own[i + 1] as Item | undefined, typed.get(x) ?? []]
    const k = put.findIndex((y) => !text(y))
    seq.push(x, ...(k < 0 ? put : put.slice(0, k)))
    // (a paragraph they split off comes after all the text that comes back there)
    if (k >= 0) split = put.slice(k)
    if (!next || next.live || !text(next)) {
      seq.push(...split)
      split = []
    }
    late = [...late, ...(joined.get(x) ?? [])]
    // (text goes past a section break to the paragraph after it)
    if (late.length && (!next || (next.live && next.unit.blocks[0].t !== 'sect' && present.indexOf(next) > present.indexOf(late[0])))) {
      seq.push(...late)
      late = []
    }
  })
  for (const { list, after } of apart.reverse()) {
    let k = after ? seq.indexOf(after) + 1 : 0
    while (text(seq[k])) k++
    seq.splice(k, 0, ...list)
  }
  return seq
}

/** `seq` by blocks: text after a table or a section break without a paragraph of its own goes to the paragraph before that */
function paragraphs(seq: Item[]): { head: Item; text: Item[] }[] {
  const out: { head: Item; text: Item[] }[] = []
  let para: { head: Item; text: Item[] } | undefined
  for (const x of seq) {
    if (text(x)) para?.text.push(x)
    else {
      out.push({ head: x, text: [] })
      if (x.unit.pid !== undefined) para = out[out.length - 1]
    }
  }
  return out
}

const isSame = (a: Span[], b: Span[]) => a.length === b.length && a.every((s, i) => s.id === b[i].id && s.n === b[i].n)
const inCells = (t: Extract<Block, { t: 'tbl' }>): (number | undefined)[] => t.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.flatMap((b) => (b.t === 'p' ? [b.pid] : b.t === 'tbl' ? inCells(b) : []))))

/** paragraph `now` with the text of `text`: each piece as it is where it stands (`old`: the paragraph the step has for it) */
function build(now: Block[], old: Block[] | undefined, text: Item[]): Paragraph[] {
  const base = now[0] as Paragraph
  const out: Paragraph[] = [{ ...base, runs: [], orig: ((old?.[0] ?? base) as Paragraph).orig, edited: true }]
  for (const x of text) {
    let at = 0
    x.unit.blocks.forEach((b, i) => {
      const p = b as Paragraph
      const n = plen(p.runs as RRun[])
      const [a, z] = [Math.max(x.at - at, 0), Math.min(x.at + x.n - at, n)]
      const last = out[out.length - 1]
      if (a < z) last.runs = [...last.runs, ...(sliceRuns(p.runs as RRun[], a, z) as Paragraph['runs'])]
      at += n
      // (the page break after this part)
      if (i + 1 < x.unit.blocks.length && x.at <= at && at < x.at + x.n) out.push({ ...(x.unit.blocks[i + 1] as Paragraph), pid: base.pid, from: base.from, orig: out[0].orig, runs: [], edited: true })
      at++
    })
  }
  for (const p of out) p.runs = normalize(p.runs as RRun[]) as Paragraph['runs']
  return out
}

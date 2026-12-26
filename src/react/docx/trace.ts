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
/** the most pieces kept of what edits took out and put in (the last edit is kept whatever its size) */
const KEPT = 50_000

/** a character (its first number), a block (see `idsOf`), or the end of one */
type Mark = number | string
/** text an edit took out: its characters, and what they read */
interface Text extends Span {
  hash: number
}
/** one place of an edit: between `prev` and `next`, `out` was and `put` is */
export interface Hunk {
  prev?: Mark
  next?: Mark
  out: (string | Text)[]
  put: (string | Span)[]
}
const endOf = (key: string) => '$' + key

/** some text of a paragraph, or the block it begins with */
type Tok = string | (Span & { text: string })

export class Trace {
  private next = 1
  private nextTyped = TYPED
  private now: Spans = new Map()
  /**
   * What the edits did, the last one last: an undo or a redo is known by it. Not the text, only its numbers and a hash. An
   * edit too long ago to be here is not known when it is taken back: its text is then as if typed anew, and stays when a
   * step is made again that took it out. Nothing is lost, and nothing is there twice.
   */
  private log: Hunk[][] = []
  private size = 0
  /** the blocks edits of the log took away */
  private away = new Set<string>()

  /** there are steps to follow the characters for */
  on = false
  private short = false

  clear() {
    this.on = false
    this.now.clear()
    this.log = []
    this.size = 0
    this.away.clear()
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

  /** a step put these there, in the place of `before` */
  set(ids: Spans, before: Block[] = []) {
    for (const b of before) if (b.t === 'p') this.now.delete(b.pid!)
    // (a guess may have had some of them elsewhere: each is in one place)
    const put = all([...ids.values()].flat())
    const cuts = cutter([put])
    for (const [pid, spans] of this.now) if (!ids.has(pid) && spans.some((s) => has(put, s))) this.now.set(pid, cuts(spans).flatMap((s) => (has(put, s) ? this.fresh(s.n) : [s])))
    for (const [pid, spans] of ids) this.now.set(pid, spans)
  }

  /** a step made now, once `changed` was told of it: `was` is what `of` gave for `before` */
  step(before: Block[], was: Spans, after: Block[]): Step {
    const [a, b] = [items(before, was), items(after, this.of(after))]
    const took = minus(a, b)
    return { took, put: minus(b, a), known: { chars: all([...a.chars, ...b.chars]), units: [...a.units, ...b.units] }, out: took, sides: { before: was, after: this.of(after) }, order: [...inOrder(before, was), ...inOrder(after, this.of(after))] }
  }

  /**
   * An edit put `next` in the place of `before` in the document (`back`: an undo or a redo; what a person typed is always
   * new). `step`: what the step of the history it goes on with did last, typing gets into that
   */
  changed(before: Block[], next: Block[], back: boolean, keep?: Keep, step?: Hunk[]): Hunk[] | undefined {
    if (!this.on) return
    const [was, now] = [unitsOf(before), unitsOf(next)]
    const followed = () => [...was, ...now].some((u) => this.now.has(u.pid!) || this.away.has(u.key))
    if (!followed()) return
    const list = () => {
      const old = this.of(was.flatMap((u) => u.blocks))
      const seq = was.flatMap((u): Tok[] => {
        if (u.pid === undefined) return [u.key]
        const text = linesOf(u.blocks)
        let at = 0
        return [u.key, ...old.get(u.pid)!.map((s) => ({ ...s, text: text.slice(at, (at += s.n)) }))]
      })
      return [seq, now.map((u) => ({ key: u.key, pid: u.pid, text: u.pid === undefined ? '' : linesOf(u.blocks) }))] as const
    }
    let found = back ? this.known(...list()) : undefined
    if (!found) {
      // (what is the same at both ends, of a look given to many, is left out)
      const alike = (a: Unit | undefined, b: Unit | undefined) => !!a && !!b && a.key === b.key && linesOf(a.blocks) === linesOf(b.blocks)
      const told = keep && ends(was, now, keep)
      while (!told && alike(was[0], now[0])) (was.shift(), now.shift())
      while (!told && alike(was[was.length - 1], now[now.length - 1])) (was.pop(), now.pop())
      if (!followed()) return
      found = this.compare(was, ...list(), back, told)
    }
    const { ids, hunks } = found
    for (const u of was) if (u.pid !== undefined) this.now.delete(u.pid)
    for (const [pid, spans] of ids) this.now.set(pid, spans)
    return this.keep(hunks, step)
  }

  /** tells where in a paragraph the characters `spans` are, each of `spans` for itself */
  finder(spans: Span[]): (pid: number) => (Span & { at: number })[] {
    const [want, cuts] = [all(spans), cutter([spans])]
    return (pid) => {
      let at = 0
      return cuts(this.peek(pid)).map((s) => ({ ...s, at: (at += s.n) - s.n })).filter((s) => has(want, s))
    }
  }

  /** the last edit there was */
  get last(): Hunk[] {
    return this.log[this.log.length - 1] ?? []
  }

  /** the last edit put `x` back at `at` in paragraph `pid`: those very characters, if it could not tell */
  again(pid: number, at: number, x: Span) {
    if (this.present([x])) return
    const spans = this.peek(pid)
    this.now.set(pid, [...cut(spans, 0, at), x, ...cut(spans, at + x.n, Infinity)])
    for (const h of this.last) h.put = [x]
  }

  /** the characters before and after `n` of them at `at` in paragraph `pid` */
  about(pid: number, at: number, n: number): Hunk {
    const spans = this.peek(pid)
    return { prev: cut(spans, at - 1, 1)[0]?.id, next: cut(spans, at + n, 1)[0]?.id, out: [], put: [] }
  }

  /**
   * Where text goes that was put in at `put` and taken out at `taken`: there if the characters about it are still next to
   * each other, else by one that is there of those it was put in at
   */
  spot(put: Hunk, taken: Hunk): { pid: number; at: number } | undefined {
    for (const [{ prev, next }, same] of [[taken, true], [put, false], [taken, false]] as const)
      for (const [mark, after] of [[prev, 1], [next, 0]] as const) {
        if (typeof mark !== 'number') continue
        const find = this.finder([{ id: mark, n: 1 }])
        for (const pid of this.now.keys())
          for (const s of find(pid)) {
            const at = s.at + after
            const now = this.about(pid, at, 0)
            if (!same || (now.prev === prev && now.next === next)) return { pid, at }
          }
      }
    return undefined
  }

  /** the character, or the start of the paragraph, that the edit which put `s` in found before it */
  origin(s: Span): Mark | undefined {
    const holds = (x: string | Span) => typeof x === 'object' && x.id <= s.id && s.id < x.id + x.n
    for (let i = this.log.length - 1; i >= 0; i--) {
      const at = this.log[i].find((h) => h.put.length && holds(h.put[0]))
      // (not one that only moved it)
      if (at && !this.log[i].some((h) => h.out.some(holds))) return at.prev
    }
    return undefined
  }

  /** the characters followed that are in the document */
  there(): Span[] {
    return all([...this.now.values()].flat())
  }

  /** the log was cut short: the paragraphs neither it nor `more`, what the history knows, has anything of are followed no longer */
  sweep(more: () => Hunk[]) {
    if (!this.short) return
    this.short = false
    const used = [...this.log.flat(), ...more()].flatMap((h) => [h.prev, h.next, ...h.out, ...h.put])
    const units = new Set(used)
    const chars = all(used.flatMap((x) => (typeof x === 'object' ? [x] : typeof x === 'number' ? [{ id: x, n: 1 }] : [])))
    const cuts = cutter([chars])
    for (const [pid, spans] of this.now) if (!units.has('p' + pid) && !cuts(spans).some((s) => has(chars, s))) this.now.delete(pid)
  }

  private keep(hunks: Hunk[], step?: Hunk[]): Hunk[] {
    const size = (l: Hunk[]) => l.reduce((n, h) => n + 1 + h.out.length + h.put.length, 0)
    const [h] = hunks
    // (typing on in one step: one edit)
    if (hunks.length === 1 && !h.out.length && step?.length === 1 && !step[0].out.length) {
      const [a, b] = [step[0].put[step[0].put.length - 1], h.put[0]]
      if (typeof a === 'object' && typeof b === 'object' && h.put.length === 1 && h.prev === a.id + a.n - 1 && b.id === a.id + a.n) {
        a.n += b.n
        return step
      }
    }
    if (!hunks.length) return hunks
    this.log.push(hunks)
    this.size += size(hunks)
    for (const h of hunks) for (const x of h.out) if (typeof x === 'string') this.away.add(x)
    if (this.size <= KEPT) return hunks
    let i = 0
    while (i < this.log.length - 1 && this.size > KEPT / 2) this.size -= size(this.log[i++])
    this.log.splice(0, i)
    this.short = true
    this.away = new Set(this.log.flatMap((l) => l.flatMap((h) => h.out.filter((x) => typeof x === 'string'))))
    return hunks
  }

  /** the edit of the log that gives `texts` when taken back in `seq`: one whose place is there, before any that only the letters fit */
  private known(seq: Tok[], texts: { key: string; pid?: number; text: string }[]): { ids: Spans; hunks: Hunk[] } | undefined {
    const size = (l: (string | Span)[]) => l.reduce((n, x) => n + (typeof x === 'string' ? 0 : x.n), 0)
    const more = texts.reduce((n, u) => n + u.text.length, 0) - size(seq)
    for (const places of [['prev', 'next'], ['end', 'start']] as const) for (let i = this.log.length - 1, tries = 0; i >= 0 && tries < 50; i--) {
      const hunks = this.log[i]
      const [out, put] = [hunks.reduce((n, h) => n + size(h.out), 0), hunks.reduce((n, h) => n + size(h.put), 0)]
      if (more > out || more < out - put) continue
      tries++
      const spans = hunks.flatMap((h) => h.out.filter((x) => typeof x === 'object'))
      if (this.present(spans, hunks.flatMap((h) => h.put.filter((x) => typeof x === 'object')))) continue
      for (const place of hunks.length > 1 ? places.filter((x) => x === 'prev') : places) {
        const list = takeBack(seq, hunks, place)
        const keys = new Map(hunks.flatMap((h) => h.out.flatMap((x): [string, string][] => (typeof x === 'string' ? [[x, x]] : []))))
        const ids = list && fits(list, texts, keys)
        if (!ids) continue
        this.log.splice(i, 1)
        this.size -= hunks.reduce((n, h) => n + 1 + h.out.length + h.put.length, 0)
        // (the other way round, for the redo)
        const read = (s: Span): Text[] =>
          seq.flatMap((x) => {
            const [a, z] = typeof x === 'string' ? [0, 0] : [Math.max(x.id, s.id), Math.min(x.id + x.n, s.id + s.n)]
            return typeof x === 'object' && a < z ? [{ id: a, n: z - a, hash: hashOf(x.text.slice(a - x.id, z - x.id)) }] : []
          })
        return { ids, hunks: hunks.map((h) => ({ prev: h.prev, next: h.next, out: h.put.flatMap((x): (string | Text)[] => (typeof x === 'string' ? [x] : read(x))), put: h.out.map((x) => (typeof x === 'string' ? keys.get(x)! : { id: x.id, n: x.n })) })) }
      }
    }
    return undefined
  }

  /** whether one of `spans` is in the document (`but`: those that go) */
  private present(spans: Span[], but: Span[] = []): boolean {
    if (!spans.length) return false
    const [want, go] = [all(spans), all(but)]
    const cuts = cutter([want, go])
    for (const l of this.now.values()) if (l.some((s) => has(want, s)) && cuts(l).some((s) => has(want, s) && !has(go, s))) return true
    return false
  }

  /** what stayed and what is new, told by the texts: each character that stayed keeps its number */
  private compare(was: Unit[], seq: Tok[], texts: { key: string; pid?: number; text: string }[], back: boolean, told?: Told): { ids: Spans; hunks: Hunk[] } {
    // (one place of one paragraph: without a list of all its characters)
    const one = !told?.mid.length && was.length === 1 && texts.length === 1 && was[0].key === texts[0].key && seq.length > 0 && texts[0].pid !== undefined
    const v: Atom[] = []
    const w: Atom[] = []
    const pairs: [number, number][] = []
    /** the characters from `x` to `y` of a paragraph, those with numbers in a row as one */
    const range = (old: Span[], text: string, x: number, y: number) => cut(old, x, y - x).map((s): Atom => ({ ...s, text: text.slice(x, (x += s.n)) }))
    if (one) {
      const [a, b] = [linesOf(was[0].blocks), texts[0].text]
      const d = told ? { at: told.head, del: a.length - told.head - told.tail, ins: b.length - told.head - told.tail } : replaced(a, b)
      const old = seq.slice(1) as Span[]
      const [head, tail] = [range(old, a, 0, d.at), range(old, a, d.at + d.del, a.length)]
      v.push({ key: was[0].key }, ...head, ...range(old, a, d.at, d.at + d.del), ...tail)
      w.push({ key: was[0].key }, ...head)
      if (d.ins) w.push({ n: d.ins, text: b.slice(d.at, d.at + d.ins) })
      w.push(...tail)
      for (let i = 0; i <= head.length; i++) pairs.push([i, i])
      for (let i = tail.length; i > 0; i--) pairs.push([v.length - i, w.length - i])
    } else {
      // (of all that stays at both ends pieces will do; between them, when it is not known what stays, each character)
      const far = told ?? alikeAt(was, texts)
      const old: Span[][] = []
      for (const x of seq) typeof x === 'string' ? old.push([]) : old[old.length - 1].push(x)
      const each = (l: Atom[]): Atom[] => (told && !told.mid.length ? l : l.flatMap(({ id, text }) => Array.from(text!, (c) => ({ id: id === undefined ? id : (id += c.length) - c.length, n: c.length, text: c }))))
      let [head, tail]: Atom[][] = [[], []]
      was.forEach((u, i) => {
        const text = u.pid === undefined ? '' : linesOf(u.blocks)
        const [a, b] = [i ? 0 : far.head, text.length - (i === was.length - 1 ? far.tail : 0)]
        if (!i) head = range(old[i], text, 0, a)
        if (i === was.length - 1) tail = range(old[i], text, b, text.length)
        v.push({ key: u.key }, ...(i ? [] : head))
        for (const x of each(range(old[i], text, a, b))) v.push(x)
        if (i === was.length - 1) v.push(...tail)
      })
      const again = (l: Atom[]) => l.map(({ n, text }): Atom => ({ n, text }))
      texts.forEach((u, i) => {
        const end = far.first ? !i : i === texts.length - 1
        const text = u.text.slice(i ? 0 : far.head, u.text.length - (end ? far.tail : 0))
        w.push({ key: u.key }, ...(i ? [] : again(head)))
        for (const x of text ? each([{ n: text.length, text }]) : []) w.push(x)
        if (end) w.push(...again(tail))
      })
      const same = (i: number, j: number) => {
        w[j].id = v[i].id
        pairs.push([i, j])
      }
      if (!told) align(v.map(name), w.map(name), same)
      else {
        // (all between what it left went: only blocks stay)
        const from = (l: Atom[], n: number) => {
          let i = 1
          for (; n > 0; i++) n -= l[i].n!
          return i
        }
        const until = (l: Atom[], to: number, n: number) => {
          for (; n > 0; to--) n -= l[to - 1].n!
          return to
        }
        const i0 = from(v, told.head)
        const i1 = until(v, v.length, told.tail)
        // (the end of the last paragraph may have gone to the first one, before a section break that stays)
        const second = w.findIndex((x, j) => j > 0 && x.key !== undefined)
        const end = told.first && second > 0 ? second : w.length
        const j1 = until(w, end, told.tail)
        for (let i = 0; i < i0; i++) same(i, i)
        if (end === w.length) for (let k = 0; i1 + k < v.length; k++) same(i1 + k, j1 + k)
        else for (let k = 0; i1 + k < v.length; k++) w[j1 + k].id = v[i1 + k].id
        const spots = (l: Atom[]) => {
          const out: number[] = []
          let at = 0
          l.forEach((x, i) => x.key === undefined && ((out[at] = i), (at += x.n!)))
          return out
        }
        const [vs, ws] = told.mid.length ? [spots(v), spots(w)] : []
        for (let k = 0; k < told.mid.length; k += 3) for (let n = 0; n < told.mid[k + 2]; n++) if (vs![told.mid[k] + n] !== undefined) w[ws![told.mid[k + 1] + n]].id = v[vs![told.mid[k] + n]].id
        let i = i0
        for (let j = i0; j < w.length; j++) {
          const x = w[j].key === undefined ? -1 : v.findIndex((y, k) => k >= i && k < i1 && y.key === w[j].key)
          if (x < 0) continue
          same(x, j)
          i = x + 1
        }
      }
      pairs.sort((a, b) => a[0] - b[0])
    }
    const mark = (l: Atom[], i: number, last = false): Mark | undefined => {
      const x = l[i] as Atom | undefined
      return !x ? undefined : (x.key ?? (x.id === undefined ? undefined : last ? x.id + x.n! - 1 : x.id))
    }
    /** what comes at `i`: a character, or the end of the block */
    const after = (l: Atom[], i: number): Mark | undefined => {
      if (i < l.length && l[i].key === undefined) return mark(l, i)
      while (--i >= 0) if (l[i].key !== undefined) return endOf(l[i].key!)
      return undefined
    }
    // the places: what went and what came between two that stayed
    const places: { i: number; i1: number; j: number; j1: number }[] = []
    let [i, j] = [0, 0]
    for (const [a, b] of [...pairs, [v.length, w.length]]) {
      if (a > i || b > j) places.push({ i, i1: a, j, j1: b })
      ;[i, j] = [a + 1, b + 1]
    }
    // text that went from the end of one paragraph to the end of another, past a block that stays (a deletion over a
    // section break leaves it)
    const runs = (l: Atom[], from: number, to: number) => {
      const out: [number, number][] = []
      for (let k = from; k < to; k++) if (l[k].key === undefined) (k > from && l[k - 1].key === undefined && out.length ? out[out.length - 1] : (out[out.push([k, k]) - 1] as [number, number]))[1] = k + 1
      return out
    }
    const ends = (l: Atom[], k: number) => k === l.length || l[k].key !== undefined
    const moved = new Set<number>()
    const away = places.flatMap((p) => runs(v, p.i, p.i1)).filter(([, e]) => ends(v, e))
    const came = places.flatMap((p) => runs(w, p.j, p.j1))
    if (!one && !told)
      for (const [a, e] of came.filter(([, e]) => ends(w, e)))
        for (const [x, y] of away) {
          let n = 0
          while (e - n > a && y - n > x && !moved.has(y - n - 1) && v[y - n - 1].text === w[e - n - 1].text) n++
          for (let k = 1; k <= n; k++) {
            w[e - k].id = v[y - k].id
            moved.add(y - k)
          }
          if (n) break
        }
    // what an undo or a redo brings back where it was, else it is new
    const used = new Set<Text>()
    for (const [a, e] of came) {
      for (let k = a; k < e; ) {
        if (w[k].id !== undefined) {
          k++
          continue
        }
        let z = k
        let str = ''
        while (z < e && w[z].id === undefined) str += w[z++].text
        const spans = (back ? this.back(str, mark(w, k - 1, true), after(w, z), used) : undefined) ?? this.typed(str.length)
        let at = 0
        for (; k < z; k++) {
          const part = cut(spans, at, w[k].n!)
          w[k].spans = part
          w[k].id = part[0].id
          at += w[k].n!
        }
      }
    }
    const ids: Spans = new Map()
    let to: Span[] = []
    let u = 0
    for (const x of w) {
      if (x.key !== undefined) {
        to = []
        const { pid } = texts[u++]
        if (pid !== undefined) ids.set(pid, to)
      } else for (const s of x.spans ?? [{ id: x.id!, n: x.n! }]) push(to, s.id, s.n)
    }
    const hunks = places.map((p): Hunk => {
      const out: Hunk['out'] = []
      let gone: { spans: Span[]; text: string } | undefined
      const flush = () => {
        let at = 0
        for (const s of gone?.spans ?? []) out.push({ ...s, hash: hashOf(gone!.text.slice(at, (at += s.n))) })
        gone = undefined
      }
      for (let k = p.i; k < p.i1; k++) {
        const x = v[k]
        if (x.key !== undefined) (flush(), out.push(x.key))
        else {
          gone ??= { spans: [], text: '' }
          push(gone.spans, x.id!, x.n!)
          gone.text += x.text
        }
      }
      flush()
      const put: Hunk['put'] = []
      let came: Span[] | undefined
      for (let k = p.j; k < p.j1; k++) {
        const x = w[k]
        if (x.key !== undefined) (put.push(...(came ?? []), x.key), (came = undefined))
        else for (const s of x.spans ?? [{ id: x.id!, n: x.n! }]) push((came ??= []), s.id, s.n)
      }
      put.push(...(came ?? []))
      return { prev: mark(v, p.i - 1, true), next: after(v, p.i1), out, put }
    })
    return { ids, hunks }
  }

  /** the numbers of `text`, which an undo or a redo put between `prev` and `next`: of the pieces that edits took out right there */
  private back(text: string, prev: Mark | undefined, next: Mark | undefined, used: Set<Text>): Span[] | undefined {
    const pieces = this.log.flatMap((l) => l.flatMap((h) => h.out.flatMap((x, i) => (typeof x === 'object' ? [{ x, prev: i ? lastOf(h.out[i - 1]) : h.prev, next: i + 1 < h.out.length ? firstOf(h.out, i + 1) : h.next }] : []))))
    const head: Span[] = []
    const tail: Span[] = []
    let [a, z] = [0, text.length]
    const take = (from: 'prev' | 'next', mark: Mark | undefined) => {
      for (let i = pieces.length - 1; mark !== undefined && i >= 0; i--) {
        const { x } = pieces[i]
        if (pieces[i][from] !== mark || x.n > z - a || used.has(x) || hashOf(from === 'prev' ? text.slice(a, a + x.n) : text.slice(z - x.n, z)) !== x.hash || this.present([x])) continue
        used.add(x)
        return x
      }
      return undefined
    }
    for (let x = take('prev', prev); x; x = a < z ? take('prev', x.id + x.n - 1) : undefined) (head.push({ id: x.id, n: x.n }), (a += x.n))
    for (let x = a < z ? take('next', next) : undefined; x; x = a < z ? take('next', x.id) : undefined) (tail.unshift({ id: x.id, n: x.n }), (z -= x.n))
    return head.length || tail.length ? [...head, ...this.typed(z - a), ...tail] : undefined
  }
}

/**
 * What an edit left, when it is known (it may be another editor's word): how much of the text of the first paragraph at its
 * start and of the last one at its end, and pieces between them, each as where it was, where it is and its length (counted
 * over the text of all paragraphs)
 */
export type Keep = [head: number, tail: number, mid?: number[]]

/** `first`: the end is in the first paragraph now, not in the last */
interface Told {
  head: number
  tail: number
  mid: number[]
  first: boolean
}

/** `keep`, when it can be so */
function ends(was: Unit[], now: Unit[], keep: unknown): Told | undefined {
  const [head, tail, mid = []] = Array.isArray(keep) ? keep : []
  const [a, z, b] = [was[0], was[was.length - 1], now[0]]
  if (!Number.isInteger(head) || !Number.isInteger(tail) || head < 0 || tail < 0 || a?.pid === undefined || z.pid === undefined || b?.key !== a.key) return undefined
  if (!Array.isArray(mid) || mid.length % 3 || !mid.every((x) => Number.isInteger(x) && x >= 0)) return undefined
  const text = linesOf(b.blocks)
  // (the pieces between them that are in it too)
  const more = mid.reduce((n, y, k) => (k % 3 === 1 && y < text.length ? n + mid[k + 1] : n), 0)
  const first = now.length === 1 || (now[1].pid === undefined && text.length === head + tail + more)
  const [from, to, last] = [linesOf(a.blocks), linesOf(z.blocks), first ? text : linesOf(now[now.length - 1].blocks)]
  const fits = (s: string, n: number) => n <= s.length && !half(s, n)
  if (![from, text].every((s) => fits(s, head)) || ![to, last].every((s) => tail <= s.length && fits(s, s.length - tail))) return undefined
  if ((was.length === 1 && head + tail > from.length) || (first && head + tail > text.length)) return undefined
  if (from.slice(0, head) !== text.slice(0, head) || to.slice(to.length - tail) !== last.slice(last.length - tail)) return undefined
  const [old, all] = [was, now].map((l) => l.map((u) => (u.pid === undefined ? '' : linesOf(u.blocks))).join(''))
  for (let k = 0, [i, j] = [head, head]; k < mid.length; k += 3) {
    const [x, y, n] = mid.slice(k, k + 3)
    if (x < i || y < j || x + n > old.length - tail || y + n > all.length || old.slice(x, x + n) !== all.slice(y, y + n)) return undefined
    if (half(old, x) || half(old, x + n) || half(all, y) || half(all, y + n)) return undefined
    ;[i, j] = [x + n, y + n]
  }
  return { head, tail, mid, first }
}

/** what both have at the start and at the end, but for some characters where they part (see `align`) */
function alikeAt(was: Unit[], texts: { key: string; pid?: number; text: string }[]): { head: number; tail: number; first: boolean } {
  const [z, y] = [was.length - 1, texts.length - 1]
  const [a, b] = [[was[0], was[z]].map((u) => (!u || u.pid === undefined ? '' : linesOf(u.blocks))), [texts[0]?.text ?? '', texts[y]?.text ?? '']]
  let [head, tail] = [0, 0]
  if (was[0]?.key === texts[0]?.key) while (head < a[0].length && a[0][head] === b[0][head]) head++
  const most = Math.min(a[1].length - (z ? 0 : head), b[1].length - (y ? 0 : head))
  while (tail < most && a[1][a[1].length - 1 - tail] === b[1][b[1].length - 1 - tail]) tail++
  ;[head, tail] = [Math.max(head - 64, 0), Math.max(tail - 64, 0)]
  return { head: head - +half(a[0], head), tail: tail - +half(a[1], a[1].length - tail), first: !y }
}

/** what a change leaves whose characters are known; none when some of it is in another order now */
export function leaves(before: Block[], was: Spans, next: Block[], ids: Spans): Keep | undefined {
  const [a, z, b, y] = [before[0], before[before.length - 1], next[0], next[1]?.t === 'sect' || next.length === 1 ? next[0] : next[next.length - 1]]
  if (a?.t !== 'p' || z.t !== 'p' || b?.t !== 'p' || y.t !== 'p' || a.pid !== b.pid) return undefined
  const cuts = cutter([[...was.values()].flat(), [...ids.values()].flat()])
  const [from, to, first, last] = [cuts(was.get(a.pid!) ?? []), cuts(was.get(z.pid!) ?? []), cuts(ids.get(b.pid!) ?? []), cuts(ids.get(y.pid!) ?? [])]
  let [i, j] = [0, 0]
  while (from[i] && from[i].id === first[i]?.id) i++
  while (j < (a.pid === z.pid ? to.length - i : to.length) && j < (b === y ? last.length - i : last.length) && to[to.length - 1 - j].id === last[last.length - 1 - j].id) j++
  const [head, tail] = [first.slice(0, i), last.slice(last.length - j)]
  const seen = new Set([...head, ...tail].map((s) => s.id))
  const at = new Map<number, number>()
  let n = 0
  for (const s of [...was.values()].flatMap(cuts)) (at.set(s.id, n), (n += s.n))
  const mid: number[] = []
  n = 0
  for (const s of [...ids.values()].flatMap(cuts)) {
    const x = seen.has(s.id) ? undefined : at.get(s.id)
    const k = mid.length - 3
    if (x !== undefined) {
      if (k >= 0 && mid[k] + mid[k + 2] === x && mid[k + 1] + mid[k + 2] === n) mid[k + 2] += s.n
      else if (k >= 0 && x < mid[k] + mid[k + 2]) return undefined
      else mid.push(x, n, s.n)
    }
    n += s.n
  }
  return mid.length ? [len(head), len(tail), mid] : [len(head), len(tail)]
}

/** a character or some that stay together, or a block (`key`) */
interface Atom {
  key?: string
  id?: number
  n?: number
  text?: string
  /** when its numbers are not in a row */
  spans?: Span[]
}
const name = (x: Atom) => (x.key === undefined ? x.text! : BLOCK + x.key)
const BLOCK = '\0'

const lastOf = (x: string | Span): Mark => (typeof x === 'string' ? x : x.id + x.n - 1)
const firstOf = (l: (string | Span)[], i: number): Mark => {
  const x = l[i]
  if (typeof x === 'object') return x.id
  for (let k = i - 1; k >= 0; k--) if (typeof l[k] === 'string') return endOf(l[k] as string)
  return x
}

function hashOf(s: string): number {
  let [a, b] = [0xdeadbeef, 0x41c6ce57]
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i)
    a = Math.imul(a ^ c, 2654435761)
    b = Math.imul(b ^ c, 1597334677)
  }
  a = Math.imul(a ^ (a >>> 16), 2246822507) ^ Math.imul(b ^ (b >>> 13), 3266489909)
  b = Math.imul(b ^ (b >>> 16), 2246822507) ^ Math.imul(a ^ (a >>> 13), 3266489909)
  return 4294967296 * (2097151 & b) + (a >>> 0)
}

type Taken = string | (Span & { text?: string; hash?: number })

/** `seq` with the places of an edit as they were: without what it put there, with what it took out again */
function takeBack(seq: Tok[], hunks: Hunk[], place: 'prev' | 'next' | 'end' | 'start'): Taken[] | undefined {
  const put = hunks.flatMap((h) => h.put)
  const [keys, spans] = [new Set(put.filter((x) => typeof x === 'string')), all(put.filter((x) => typeof x === 'object'))]
  // (cut where something goes or comes)
  const marks = hunks.flatMap((h): Span[] => [...(typeof h.prev === 'number' ? [{ id: h.prev, n: 1 }] : []), ...(typeof h.next === 'number' ? [{ id: h.next, n: 1 }] : [])])
  const cuts = cutter([spans, marks])
  let list: (Taken & {})[] = seq.flatMap((x): Taken[] => (typeof x === 'string' ? [x] : cuts([x]).map((s) => ({ ...s, text: x.text.slice(s.id - x.id, s.id - x.id + s.n) }))))
  // (where the places are is told before what was put there goes)
  const at = (h: Hunk): number => {
    const after = h.prev === undefined ? -1 : list.findIndex((x) => lastOf(x) === h.prev)
    let before = h.next === undefined ? -1 : list.findIndex((x) => (typeof x === 'object' ? x.id : undefined) === h.next)
    if (before < 0 && typeof h.next === 'string') {
      before = list.findIndex((x) => typeof x === 'string' && endOf(x) === h.next)
      if (before >= 0) do before++
      while (before < list.length && typeof list[before] === 'object')
    }
    if (place === 'end') return list.length
    if (place === 'start') return 0
    return place === 'prev' ? (after >= 0 ? after + 1 : before >= 0 ? before : hunks.length > 1 ? (h === hunks[0] && h.prev === undefined ? 0 : list.length) : -1) : before
  }
  const to = hunks.map(at)
  if (to.some((k) => k < 0)) return undefined
  const out: Taken[] = []
  for (let i = 0; i <= list.length; i++) {
    hunks.forEach((h, k) => to[k] === i && out.push(...h.out))
    const x = list[i]
    if (i < list.length && !(typeof x === 'string' ? keys.has(x) : has(spans, x))) out.push(x)
  }
  return out
}

/** the numbers of `texts`, when they are what `list` has; a table that comes back (one of `keys`) may have another id now, told there */
function fits(list: Taken[], texts: { key: string; pid?: number; text: string }[], keys: Map<string, string>): Spans | undefined {
  const out: Spans = new Map()
  const table = (x: string | undefined) => !!x && /^[ti]/.test(x)
  let [u, at] = [-1, 0]
  let to: Span[] = []
  for (const x of list) {
    if (typeof x === 'string') {
      const key = u >= 0 && at !== texts[u].text.length ? undefined : texts[++u]?.key
      if (key !== x && !(keys.has(x) && table(x) && table(key))) return undefined
      if (keys.has(x)) keys.set(x, key!)
      at = 0
      to = []
      if (texts[u].pid !== undefined) out.set(texts[u].pid!, to)
      continue
    }
    const { text } = texts[u] ?? { text: '' }
    if (at + x.n > text.length || (x.text !== undefined ? !text.startsWith(x.text, at) : hashOf(text.slice(at, at + x.n)) !== x.hash)) return undefined
    push(to, x.id, x.n)
    at += x.n
  }
  return u === texts.length - 1 && (u < 0 || at === texts[u].text.length) ? out : undefined
}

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

const MARK = /^[\p{M}\p{EMod}\u200d]/u
const FLAG = /^\p{RI}/u
/** whether `b`, what comes after character `a`, is shown as one with it: an accent, a part of an emoji */
const joined = (a: string | undefined, b: string | undefined) => !!a && !!b && (MARK.test(b) || a.endsWith('\u200d') || (FLAG.test(b) && FLAG.test(a)))

/** whether `i` is in the middle of a character written as two units */
const half = (s: string, i: number) => i > 0 && i < s.length && (s.charCodeAt(i) & 0xfc00) === 0xdc00 && (s.charCodeAt(i - 1) & 0xfc00) === 0xd800

/**
 * The one range of `a` replaced to give `b` (see `textDiff`), never a part of a character written as two units. Where text
 * was replaced by other text, what is shown as one was replaced as one: two emoji may begin or end alike.
 */
function replaced(a: string, b: string): { at: number; del: number; ins: number } {
  let { at, del, ins } = textDiff(a, b) ?? { at: a.length, del: 0, ins: 0 }
  // (put in or taken out only: the same a unit before is as good)
  if ((!del || !ins) && (half(a, at) || half(b, at) || half(a, at + del) || half(b, at + ins)) && a[at - 1] === (ins ? b[at + ins - 1] : a[at + del - 1])) at--
  const before = (s: string, i: number) => s.slice(half(s, i - 1) ? i - 2 : Math.max(i - 1, 0), i)
  const after = (s: string, i: number) => s.slice(i, i + 2)
  const inside = (s: string, i: number) => half(s, i) || (del > 0 && ins > 0 && joined(before(s, i), after(s, i)))
  while (at > 0 && (inside(a, at) || inside(b, at))) (at--, del++, ins++)
  while (at + del < a.length && at + ins < b.length && (inside(a, at + del) || inside(b, at + ins))) (del++, ins++)
  return { at, del, ins }
}

/**
 * Tells which of `a` are still in `b`: all but one range replaced by another, or what is left between the blocks both
 * have there. Of two that both changed, one has to be the other without some of its characters: else it was replaced.
 */
function align(a: string[], b: string[], same: (i: number, j: number) => void) {
  const block = (x: string) => x.startsWith(BLOCK)
  const part = (a0: number, a1: number, b0: number, b1: number, blocks: boolean) => {
    const [i0, i1] = [a0, a1]
    const [j0, j1] = [b0, b1]
    while (a0 < a1 && b0 < b1 && a[a0] === b[b0]) (a0++, b0++)
    while (a0 < a1 && b0 < b1 && a[a1 - 1] === b[b1 - 1]) (--a1, --b1)
    // (what is shown as one is replaced as one: see `replaced`)
    if (a0 < a1 && b0 < b1) {
      while (a0 > i0 && !block(a[a0 - 1]) && (joined(a[a0 - 1], a[a0]) || joined(b[b0 - 1], b[b0]))) (a0--, b0--)
      while (a1 < i1 && !block(a[a1]) && (joined(a[a1 - 1], a[a1]) || joined(b[b1 - 1], b[b1]))) (a1++, b1++)
    }
    for (let k = 0; i0 + k < a0; k++) same(i0 + k, j0 + k)
    for (let k = 1; i1 - k >= a1; k++) same(i1 - k, j1 - k)
    if (a0 === a1 || b0 === b1) return
    if (blocks) {
      const at = new Map<string, number>()
      for (let i = a0; i < a1; i++) if (block(a[i])) at.set(a[i], i)
      let [i, j] = [a0, b0]
      for (let k = b0; k < b1; k++) {
        const x = block(b[k]) ? at.get(b[k]) : undefined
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

/** what of `x` is among the characters `chars` (see `Trace.there`) and `units` */
export function among(x: Items, chars: Span[], units: Set<string>): Items {
  return { chars: cutter([chars])(x.chars).filter((s) => has(chars, s)), units: x.units.filter((u) => units.has(u)) }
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
  // what others typed: what it was put in after
  const typedAt = new Map<number, Mark>()
  for (const s of now.length ? cutter([step.known.chars])([...nowIds.values()].flat()) : []) {
    if (has(step.known.chars, s)) continue
    let mark = trace.origin(s)
    for (let k = 0; k < 100 && typeof mark === 'number' && !has(step.known.chars, { id: mark, n: 1 }); k++) mark = trace.origin({ id: mark, n: 1 })
    if (mark !== undefined) typedAt.set(s.id, mark)
  }
  const marks = [...typedAt.values()].flatMap((m) => (typeof m === 'number' ? [{ id: m, n: 1 }] : []))
  const atoms = cutter([...[items(to, toIds), items(was, wasIds), items(now, nowIds), step.known, kill, step.out].map((x) => x.chars), marks])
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
  const lines = paragraphs(arrange(own, present, known, dies, side, typedAt))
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
function arrange(all: Item[], present: Item[], known: Set<number | string>, dies: Set<number | string>, side: 'before' | 'after', typedAt: Map<number, Mark>): Item[] {
  const lines: Item[][] = []
  for (const x of present) text(x) ? lines[lines.length - 1].push(x) : lines.push([x])
  // a paragraph that goes: text others joined to it stays there, with what they typed. (Typed only, it goes with what is
  // next to it. Taken back: that too stays there, but only when none of its own text
  // does: else the step had split it off)
  const leaves = new Set<Item>()
  for (const [head, ...line] of lines) {
    const put = line.filter((x) => !known.has(x.id))
    if (head.unit.pid === undefined || !dies.has(head.id) || !(side === 'before' ? put.length : put.some((x) => (x.id as number) < TYPED)) || (side === 'before' && line.some((x) => known.has(x.id) && !dies.has(x.id)))) continue
    for (const x of [head, ...put]) leaves.add(x)
  }
  const own = all.filter((x) => !leaves.has(x))
  const ours = new Set(own.map((x) => x.id))
  // (typed text comes after what it was typed after, when that comes back now)
  const back = new Map(own.flatMap((x) => (x.live ? [] : [[x.id, x] as const])))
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
        else add(typed, (text(x) && back.get(typedAt.get(x.id as number)!)) || near, x)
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
    // (one split off at the start, right there)
    if (k >= 0) text(x) || k ? (split = put.slice(k)) : seq.push(...put.slice(k))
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

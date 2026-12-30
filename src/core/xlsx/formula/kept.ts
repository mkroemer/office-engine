/**
 * What the formulas of one recalculation work out of the cells of a range, once for all that read it: where each value
 * is, the values in order, the totals. A column of n lookups over n rows read the range once but searched it n times.
 *
 * Nothing here is ever brought up to date: it is made from values that do not change. A block of cells the provider
 * keeps (`keep`) is an array of its own, dropped with all made from it when one of its columns is stored in; a running
 * range only grows, and is dropped when a cell already taken is stored in. Every answer is the one that reading the
 * cells one by one gives; where that cannot be told (`undefined`), the function reads them.
 */
import { getDayFirst } from './dates'
import { FormulaError, type Value } from './types'
import { compare, compareText, fold, numEq, plain, type Equality } from './values'

/** ranges of fewer cells are read as they are: nothing made of them would pay */
const SMALL = 32

/** the totals of a running range are marked every this many cells, and added up from the last mark */
const MARK_CELLS = 64

/**
 * The work done, counted, for the tests of its cost (a time says little on a busy machine): cells read by ranges,
 * cells walked to make something of them, answers taken from what was made, the running ranges, what they hold and
 * how many of them a value stored looked at.
 */
export const work = { read: 0, walked: 0, served: 0, runs: 0, met: 0, listed: 0, marks: 0, charged: 0 }

/** where a value is: one position, or several (most values of a list of keys are there once) */
type Where = number | number[]

function put<K>(m: Map<K, Where>, k: K, i: number) {
  const w = m.get(k)
  if (w === undefined) m.set(k, i)
  else if (typeof w === 'number') m.set(k, [w, i])
  else w.push(i)
}

const all = (w: Where | undefined): number[] => (w === undefined ? [] : typeof w === 'number' ? [w] : w)

/** two lists of positions, each in order, as one in order */
function merge(a: number[], b: number[]): number[] {
  if (!a.length || !b.length) return a.length ? a : b
  const out: number[] = []
  for (let i = 0, j = 0; i < a.length || j < b.length; ) out.push(j >= b.length || a[i] < b[j] ? a[i++] : b[j++])
  return out
}

/** what the aggregates of one range need of it */
export interface Tally {
  sum: number
  /** the numbers, and the cells that hold anything */
  count: number
  filled: number
  min: number
  max: number
  /** the first error, row by row */
  error?: FormulaError
}

export const newTally = (): Tally => ({ sum: 0, count: 0, filled: 0, min: Infinity, max: -Infinity })

function tallyValue(t: Tally, v: Value) {
  if (v === null) return
  t.filled++
  if (typeof v === 'number') {
    t.count++
    t.sum += v
    t.min = Math.min(t.min, v)
    t.max = Math.max(t.max, v)
  } else if (v instanceof FormulaError) t.error ??= v
}

/** the number a double is next to, away from zero or towards it */
const f64 = new Float64Array(1)
const u32 = new Uint32Array(f64.buffer)
const LOW = new Uint8Array(new Uint32Array([1]).buffer)[0] === 1 ? 0 : 1
function beside(x: number, away: boolean): number {
  f64[0] = x
  if (away) {
    if (u32[LOW] === 0xffffffff) u32[1 - LOW]++
    u32[LOW]++
  } else {
    if (u32[LOW] === 0) u32[1 - LOW]--
    u32[LOW]--
  }
  return f64[0]
}

/** the first place in a list where `after` holds; it holds of everything past there too */
function firstWhere(n: number, after: (i: number) => boolean): number {
  let lo = 0
  let hi = n
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (after(mid)) hi = mid
    else lo = mid + 1
  }
  return lo
}

type Ordered = number | string | boolean

/** the values of one type, smallest first, each with the first and the last cell it is in */
interface Groups {
  value: Ordered[]
  first: number[]
  last: number[]
}

export class Cells {
  private uses = 0
  /** by value, up to `indexed` of the list */
  private indexed = 0
  private numbers!: Map<number, Where>
  private texts!: Map<string, Where>
  private others!: Map<boolean | string | null, Where>
  private errors!: Map<string, Where>
  /** a text beyond plain ASCII (the collator says what it equals), a number that is not finite (it "equals" every other) */
  private odd = false
  private wild = false
  /** the numbers that texts read as, for the formulas that read a date with the month first and for those with the day first */
  private asNumber: Partial<Record<'month' | 'day', { upTo: number; where: Map<number, Where> }>> = {}
  private sortedBy?: Map<string, Groups | null>
  private runs?: Map<string, { at: number[]; best: Ordered[] } | null>
  /** the totals of all the cells; those of a running range are marked as they are asked: see `tally` */
  private total?: Tally
  private marks: number[] = []
  private sorted?: number[] | FormulaError | null
  /** lists put together from several (empty cells and empty texts, a number and the texts reading as it), by condition */
  private joined?: Map<string, { upTo: number; at: number[] }>
  /** results worked out of these cells (SUMIF of a value), by what was asked */
  private made?: Map<string, number | FormulaError>
  get results(): Map<string, number | FormulaError> {
    return (this.made ??= new Map())
  }

  /** `list`: the cells row by row, `w` to a row; that of a running range (`grows`) is appended to, by whole rows */
  constructor(
    readonly list: Value[],
    readonly w: number,
    private readonly grows = false,
  ) {}

  /** whether to go by what can be made of the cells: not for few of them, nor the first time (one formula reads them once) */
  ready(): boolean {
    const ready = this.list.length >= SMALL && ++this.uses > 1
    if (ready) work.served++
    return ready
  }

  private index() {
    // (made when first asked: most running ranges are only added up)
    if (!this.numbers) [this.numbers, this.texts, this.others, this.errors] = [new Map(), new Map(), new Map(), new Map()]
    work.walked += this.list.length - this.indexed
    for (let i = this.indexed; i < this.list.length; i++) {
      const v = this.list[i]
      if (typeof v === 'number') {
        if (!Number.isFinite(v)) this.wild = true
        put(this.numbers, v, i)
      } else if (typeof v === 'string') {
        if (!plain(v)) this.odd = true
        put(this.texts, fold(v), i)
      } else if (v instanceof FormulaError) put(this.errors, v.code, i)
      else put(this.others, v, i)
    }
    this.indexed = this.list.length
  }

  /** the cells holding a number equal to `x` as `numEq` has it: the number itself and the doubles within reach of it */
  private equalNumbers(x: number): number[] {
    const found = [this.numbers.get(x)]
    if (x !== 0) {
      for (const away of [true, false]) {
        for (let y = beside(x, away); y !== x && numEq(y, x); y = beside(y, away)) found.push(this.numbers.get(y))
      }
    }
    return found.reduce<number[]>((at, w) => (w === undefined ? at : merge(at, all(w))), [])
  }

  /** the first cell equal to `x` as a lookup has it (`valueEq`), or the last one; -1 if none; undefined: read them */
  find(x: Value, last: boolean): number | undefined {
    this.index()
    let where: number[]
    if (x === null || typeof x === 'boolean') where = all(this.others.get(x))
    else if (typeof x === 'number') {
      if (this.wild || !Number.isFinite(x)) return undefined
      where = this.equalNumbers(x)
    } else if (typeof x !== 'string') return -1
    else if (!this.odd && plain(x)) where = all(this.texts.get(fold(x)))
    else {
      // (beyond ASCII equality is the collator's: found among the texts in its order)
      const g = this.groups('string')!
      const i = firstWhere(g.value.length, (k) => compareText(g.value[k] as string, x) >= 0)
      if (i >= g.value.length || compareText(g.value[i] as string, x) !== 0) return -1
      return last ? g.last[i] : g.first[i]
    }
    return where.length ? where[last ? where.length - 1 : 0] : -1
  }

  /** the values of a type in order (null: they cannot be put in one, or two numbers are so close as to be equal) */
  private groups(type: 'number' | 'string' | 'boolean'): Groups | null {
    let g = (this.sortedBy ??= new Map()).get(type)
    if (g !== undefined) return g
    work.walked += this.list.length
    const at: number[] = []
    for (let i = 0; i < this.list.length; i++) if (typeof this.list[i] === type) at.push(i)
    const order = (i: number, j: number) => (type === 'string' ? compareText(this.list[i] as string, this.list[j] as string) : Number(this.list[i]) - Number(this.list[j]))
    at.sort((i, j) => order(i, j) || i - j)
    g = { value: [], first: [], last: [] }
    for (let k = 0; k < at.length; k++) {
      const i = at[k]
      const v = this.list[i] as Ordered
      if (k && order(at[k - 1], i) === 0) g.last[g.last.length - 1] = i
      else {
        if (type === 'number' && k && numEq(this.list[at[k - 1]] as number, v as number)) {
          g = null
          break
        }
        g.value.push(v)
        g.first.push(i)
        g.last.push(i)
      }
    }
    if (type === 'number' && at.some((i) => !Number.isFinite(this.list[i]))) g = null
    this.sortedBy!.set(type, g)
    return g
  }

  /**
   * The approximate match of data in order: of the cells of the type of `x`, the last one not past it (`dir` 1: not
   * above, -1: not below) before the first one that is; -1 if none. (The data need not be in order: the answer is the
   * one a walk from the start gives. The first cell past `x` is where the largest so far first is.)
   */
  approx(x: Value, dir: 1 | -1): number | undefined {
    if (typeof x !== 'number' && typeof x !== 'string' && typeof x !== 'boolean') return -1
    // (a number that is not finite is `numEq` to every other: there is no order to go by)
    if (typeof x === 'number' && !Number.isFinite(x)) return undefined
    const key = `${typeof x}${dir}`
    let run = (this.runs ??= new Map()).get(key)
    if (run === undefined) {
      work.walked += this.list.length
      run = { at: [], best: [] }
      let best: Ordered | undefined
      for (let i = 0; i < this.list.length; i++) {
        const v = this.list[i]
        if (typeof v !== typeof x) continue
        if (typeof v === 'number' && !Number.isFinite(v)) {
          run = null
          break
        }
        const o = v as Ordered
        // (numbers by their exact value: the largest, not one `numEq` to it that came before)
        if (best === undefined || (typeof o === 'string' ? compareText(o, best as string) * dir > 0 : (Number(o) - Number(best)) * dir > 0)) best = o
        run.at.push(i)
        run.best.push(best)
      }
      this.runs!.set(key, run)
    }
    if (!run) return undefined
    const k = firstWhere(run.at.length, (i) => compare(run!.best[i], x) * dir > 0)
    return k ? run.at[k - 1] : -1
  }

  /** the cell holding the smallest value above `x` (`dir` 1) or the largest below it: the first such cell, or the last */
  beyond(x: Value, dir: 1 | -1, last: boolean): number | undefined {
    if (typeof x !== 'number' && typeof x !== 'string' && typeof x !== 'boolean') return -1
    const g = this.groups(typeof x as 'number' | 'string' | 'boolean')
    if (!g) return undefined
    const n = g.value.length
    const i = dir === 1 ? firstWhere(n, (k) => compare(g.value[k], x) > 0) : firstWhere(n, (k) => compare(g.value[k], x) >= 0) - 1
    if (i < 0 || i >= n) return -1
    return last ? g.last[i] : g.first[i]
  }

  /** the cells a condition that is an equality holds of, in order; undefined: read them */
  where(eq: Equality): number[] | undefined {
    this.index()
    if (eq.type === 'text') return all(this.texts.get(eq.text))
    if (eq.type === 'boolean') return all(this.others.get(eq.value))
    if (eq.type === 'error') return all(this.errors.get(eq.code))
    if (eq.type === 'blank') {
      const empty = all(this.others.get(null))
      return eq.text ? this.join('blank', () => merge(empty, all(this.texts.get('')))) : empty
    }
    const n = eq.n
    if (this.wild || !Number.isFinite(n)) return undefined
    // a text that reads as the number is equal to it too
    const order = getDayFirst() ? 'day' : 'month'
    const t = (this.asNumber[order] ??= { upTo: 0, where: new Map() })
    work.walked += this.list.length - t.upTo
    for (let i = t.upTo; i < this.list.length; i++) {
      const v = this.list[i]
      if (typeof v !== 'string') continue
      const read = eq.read(v)
      if (read !== null) put(t.where, read, i)
    }
    t.upTo = this.list.length
    return this.join(`${order}${n}`, () => merge(this.equalNumbers(n), all(t.where.get(n))))
  }

  /** what `make` puts together, once for as long as the list is */
  private join(key: string, make: () => number[]): number[] {
    let j = (this.joined ??= new Map()).get(key)
    if (j?.upTo !== this.list.length) this.joined!.set(key, (j = { upTo: this.list.length, at: make() }))
    return j.at
  }

  /** the totals of the first `h` rows */
  tally(h: number): Tally {
    work.served++
    if (!this.grows) {
      if (!this.total) {
        this.total = newTally()
        for (const v of this.list) tallyValue(this.total, v)
        work.walked += this.list.length
      }
      return this.total
    }
    // five numbers every `stride` rows (a running range holds no error): a total of each row would cost many times
    // the cells themselves, over the many ranges that each start at a row of their own
    const stride = Math.max(1, Math.ceil(MARK_CELLS / this.w))
    const marked = () => this.marks.length / 5
    const upTo = (mark: number, rows: number): Tally => {
      const m = this.marks
      const at = mark * 5 - 5
      const t = mark ? { sum: m[at], count: m[at + 1], filled: m[at + 2], min: m[at + 3], max: m[at + 4] } : newTally()
      for (let i = mark * stride * this.w; i < rows * this.w; i++) tallyValue(t, this.list[i])
      work.walked += (rows - mark * stride) * this.w
      return t
    }
    while ((marked() + 1) * stride <= h) {
      const t = upTo(marked(), (marked() + 1) * stride)
      this.marks.push(t.sum, t.count, t.filled, t.min, t.max)
      work.marks += 5
    }
    return upTo(Math.floor(h / stride), h)
  }

  /** the numbers, smallest first (shared: not to be changed), or the first error; undefined: they cannot be put in order */
  numbersSorted(): number[] | undefined {
    work.served++
    if (this.sorted === undefined) {
      work.walked += this.list.length
      const out: number[] = []
      let failed: FormulaError | undefined
      let nan = false
      for (const v of this.list) {
        if (typeof v === 'number') {
          if (Number.isNaN(v)) nan = true
          out.push(v)
        } else if (v instanceof FormulaError) {
          failed = v
          break
        }
      }
      this.sorted = failed ?? (nan ? null : out.sort((a, b) => a - b))
    }
    if (this.sorted instanceof FormulaError) throw this.sorted
    return this.sorted ?? undefined
  }
}

/** a block the provider keeps, and what was made of its cells: all of them, or one of its rows or columns */
interface Block {
  id: number
  lines: Map<string, Cells>
}

const blocks = new WeakMap<Value[][], Block>()
let ids = 0

/** the rows are kept by the provider and never change: what is made of them is kept with them */
export function keep(rows: Value[][]) {
  blocks.set(rows, { id: ++ids, lines: new Map() })
}

/** a number that tells a kept block from every other; undefined for rows that are not kept */
export const blockId = (rows: Value[][]) => blocks.get(rows)?.id

/** the cells of a kept block (all of them, row by row, or its column / row `at`); undefined for rows that are not kept */
export function cellsOf(rows: Value[][], line: 'all' | 'col' | 'row' = 'all', at = 0): Cells | undefined {
  const b = blocks.get(rows)
  if (!b) return undefined
  const key = line === 'all' ? line : line + at
  let c = b.lines.get(key)
  if (!c) {
    if (line === 'col') c = new Cells(rows.map((row) => row[at]), 1)
    else if (line === 'row') c = new Cells(rows[at], rows[at].length)
    else c = new Cells(rows.length === 1 ? rows[0] : rows.flat(), rows[0]?.length ?? 1)
    b.lines.set(key, c)
  }
  return c
}

/** Function-definition plumbing: evaluator interface, arity, array lifting, argument visitors. */
import { type Cells, type Tally } from './kept'
import type { Ast } from './parser'
import { ERR, FormulaError, type Value } from './types'
import type { CellProvider } from './types'
import { ArrayV, LambdaV, RangeV, RefsV, UnionV, toNum, type Val } from './values'

/** What a function implementation may ask of the evaluator. */
export interface Ev {
  readonly sheet: string | undefined
  /** 0-based formula cell position */
  readonly r: number
  readonly c: number
  evaluate(ast: Ast, top: boolean): Val
  cell(sheet: string | undefined, r: number, c: number): Value
  /** visit cells of a range (whole-row/col ranges clipped to the provider's bounds) */
  forEach(rg: RangeV, cb: (v: Value, i: number, j: number) => void): void
  /**
   * The totals of a range, when they are kept (a range many formulas read, or a running one). Otherwise `each` gets
   * its cells, as `forEach` gives them, and the answer is undefined.
   */
  tally(rg: RangeV, each: (v: Value) => void): Tally | undefined
  /**
   * What is kept of the cells of a range that formulas share. Otherwise `each` gets them, as `forEach` gives them (an
   * error it throws stops the reading there), and the answer is undefined.
   */
  shared(rg: RangeV, each: (v: Value) => void): Cells | undefined
  /** the cells of a running range (`SUM(A$1:A7)` filled down) and how many are of this one; undefined: it is not one */
  running(rg: RangeV): { cells: Cells; n: number; h: number } | undefined
  /** 2-D values of a range/array/scalar (clipped like forEach); unions -> #VALUE! thrown */
  toArray(v: Val): Value[][]
  /** single value: 1x1 range -> cell, larger range -> implicit intersection, array -> top-left */
  scalar(v: Val): Value
  /** operator operand: scalar, or 2-D data when array-evaluated (top=false) */
  operand(v: Val, top: boolean): Value | Value[][]
  /** whether a range where one value goes gives the one of the formula's own row or column (see `EvalContext.legacy`) */
  intersects(): boolean
  /** as `operand`, for the places that take one value or work on each of an array: a range of the older formula language is intersected */
  single(v: Val, top: boolean): Value | Value[][]
  /** INDIRECT: the reference a text is (A1 text only when `a1`); #REF! when it is none */
  reference(text: string, a1: boolean): Val
  hasSheet(name: string): boolean
  now(): Date
  /** what the cells come from: the optional parts of it (sheet names, formulas, tables…) are asked by the functions that need them */
  readonly provider: CellProvider
  /** calls a function value (a LAMBDA, a function named as an argument) with values; an error when it is not one */
  invoke(f: Val, args: (Val | undefined)[]): Val
  /** LET(name, value, …, result) */
  letIn(args: Ast[], top: boolean): Val
  /** LAMBDA(parameter, …, body) */
  lambda(args: Ast[]): Val
  /** ISOMITTED(parameter) */
  omitted(arg: Ast): Val
}

export type EagerFn = (args: Val[], ev: Ev, top: boolean) => Val
export type LazyFn = (args: Ast[], ev: Ev, top: boolean) => Val

export type FnDef =
  /**
   * args evaluated first; `scalarArgs` => args inherit the caller's top-level (implicit intersection) context.
   * `single`: the arguments that are single values, an array there giving an array of results (see `lift`).
   */
  | { kind: 'eager'; min: number; max: number; scalarArgs: boolean; fn: EagerFn; single?: (i: number, n: number) => boolean }
  /** receives unevaluated args (IF, IFERROR, CHOOSE, ...) */
  | { kind: 'lazy'; min: number; max: number; fn: LazyFn }

export const INF = Number.POSITIVE_INFINITY

/** Run f, converting a thrown FormulaError into a value. */
export function guard<T>(f: () => T): T | FormulaError {
  try {
    return f()
  } catch (e) {
    if (e instanceof FormulaError) return e
    throw e
  }
}

/** Pick (i,j) from 2-D data with 1-row/1-col broadcasting; out of shape -> #N/A. */
export function pick<T>(d: T[][], i: number, j: number): T | FormulaError {
  const r = d.length === 1 ? 0 : i
  const c = d[0].length === 1 ? 0 : j
  return r < d.length && c < d[0].length ? d[r][c] : ERR.NA
}

/**
 * Scalar function, lifted element-wise over array arguments (array formulas / SUMPRODUCT(LEN(A1:A3))).
 * At the formula top level a multi-cell range argument is implicitly intersected instead.
 */
export function S(min: number, max: number, f: (a: Value[], ev: Ev) => Value): FnDef {
  return {
    kind: 'eager',
    min,
    max,
    scalarArgs: true,
    fn: (args, ev, top) => {
      let h = 1
      let w = 1
      let lifted = false
      const xs = args.map((a): Value | Value[][] => {
        if (a instanceof RangeV) {
          if (a.h === 1 && a.w === 1) return ev.cell(a.sheet, a.r0, a.c0)
          if (top || ev.intersects()) return ev.scalar(a)
        } else if (a instanceof ArrayV) {
          if (a.h === 1 && a.w === 1) return a.data[0][0]
        } else if (a instanceof UnionV || a instanceof RefsV || a instanceof LambdaV) return ERR.VALUE
        else return a
        const d = ev.toArray(a)
        lifted = true
        h = Math.max(h, d.length)
        w = Math.max(w, d[0].length)
        return d
      })
      if (!lifted) return guard(() => f(xs as Value[], ev))
      const out: Value[][] = []
      for (let i = 0; i < h; i++) {
        const row: Value[] = []
        for (let j = 0; j < w; j++) {
          const vals = xs.map((x) => (Array.isArray(x) ? pick(x, i, j) : x))
          row.push(guard(() => f(vals, ev)))
        }
        out.push(row)
      }
      return new ArrayV(out)
    },
  }
}

/** Function taking ranges/arrays as-is (args evaluated in array context). */
export function A(min: number, max: number, fn: EagerFn): FnDef {
  const single = (fn as Lifted).single
  return single ? { kind: 'eager', min, max, scalarArgs: false, fn, single } : { kind: 'eager', min, max, scalarArgs: false, fn }
}

type Lifted = EagerFn & { single?: (i: number, n: number) => boolean }

/**
 * The result of working on each element of h × w arrays: element (i, j) is what `at` gives there. One that gives many
 * itself (the whole rows INDEX gives, an array taken for an element) gives the element its own cell there, and the
 * result grows to hold it.
 */
export function spread(ev: Ev, h: number, w: number, at: (i: number, j: number) => Val): ArrayV {
  const got: (Value | Value[][])[][] = []
  let rows = h
  let cols = w
  for (let i = 0; i < h; i++) {
    got.push([])
    for (let j = 0; j < w; j++) {
      const v = at(i, j)
      const many = (v instanceof RangeV || v instanceof ArrayV) && v.h * v.w > 1
      const x = many ? ev.toArray(v) : guard(() => ev.scalar(v))
      if (Array.isArray(x)) {
        rows = Math.max(rows, x.length)
        cols = Math.max(cols, x[0].length)
      }
      got[i].push(x)
    }
  }
  const out: Value[][] = []
  for (let i = 0; i < rows; i++) {
    const row: Value[] = []
    for (let j = 0; j < cols; j++) {
      const x = pick(got, i, j)
      row.push(Array.isArray(x) ? pick(x, i, j) : (x as Value))
    }
    out.push(row)
  }
  return new ArrayV(out)
}

/**
 * A function over ranges that also takes single values (the criterion of COUNTIF, the rank of LARGE, the value
 * VLOOKUP looks up): given an array where it takes one (`single` says which arguments), it computes once per
 * element and gives an array. `SUM(COUNTIF(r,{"x","y"}))` counts both, `SUMPRODUCT(1/COUNTIF(r,r))` each cell of r.
 * A range there is taken whole too, unless the formula's own cell picks one of it (the top level).
 * `whole` (INDEX, LOOKUP): an element keeps its own cell of what is many (see `spread`); and in a formula of the
 * older language they are not lifted at all, but take one value of a range or an array.
 */
export function lift(single: (i: number, n: number) => boolean, fn: EagerFn, whole = false): EagerFn {
  const lifted: Lifted = (args, ev, top) => {
    let h = 1
    let w = 1
    let any = false
    if (whole && ev.intersects()) return fn(args, ev, top)
    const data = args.map((a, i): Value[][] | null => {
      if (!single(i, args.length)) return null
      if (a instanceof ArrayV ? a.h * a.w <= 1 : !(a instanceof RangeV) || top || ev.intersects() || a.h * a.w <= 1) return null
      const d = ev.toArray(a)
      any = true
      h = Math.max(h, d.length)
      w = Math.max(w, d[0]?.length ?? 0)
      return d
    })
    if (!any) return fn(args, ev, top)
    const at = (i: number, j: number) => guard(() => fn(args.map((a, k) => (data[k] ? pick(data[k], i, j) : a)), ev, top))
    if (whole) return spread(ev, h, w, at)
    const out: Value[][] = []
    for (let i = 0; i < h; i++) {
      const row: Value[] = []
      for (let j = 0; j < w; j++) row.push(guard(() => ev.scalar(at(i, j))))
      out.push(row)
    }
    return new ArrayV(out)
  }
  lifted.single = single
  return lifted
}

/** `fn` given an array of references (`OFFSET` of arrays): it works on each, as on an element of an array */
export function eachRef(fn: EagerFn, args: Val[], ev: Ev, top: boolean): Val {
  let h = 1
  let w = 1
  for (const a of args) {
    if (!(a instanceof RefsV)) continue
    h = Math.max(h, a.data.length)
    w = Math.max(w, a.data[0].length)
  }
  return spread(ev, h, w, (i, j) => guard(() => fn(args.map((a) => (a instanceof RefsV ? pick(a.data, i, j) : a)), ev, top)))
}

/** Lazy function (receives ASTs). */
export function L(min: number, max: number, fn: LazyFn): FnDef {
  return { kind: 'lazy', min, max, fn }
}

/** Visit every value of an argument: cells/array items via `inRange`, direct scalars via `direct`. */
export function visit(a: Val, ev: Ev, inRange: (v: Value) => void, direct: (v: Value) => void): void {
  if (a instanceof RangeV) ev.forEach(a, inRange)
  else if (a instanceof UnionV) for (const r of a.areas) ev.forEach(r, inRange)
  else if (a instanceof ArrayV) for (const row of a.data) for (const v of row) inRange(v)
  else if (a instanceof LambdaV || a instanceof RefsV) direct(ERR.VALUE)
  else direct(a)
}

/** Numbers of aggregate args: ranges contribute numbers only, direct scalars coerce; errors throw. */
export function eachNum(args: Val[], ev: Ev, cb: (n: number) => void): void {
  for (const a of args)
    visit(
      a,
      ev,
      (v) => {
        if (typeof v === 'number') cb(v)
        else if (v instanceof FormulaError) throw v
      },
      (v) => {
        const n = toNum(v)
        if (n instanceof FormulaError) throw n
        cb(n)
      },
    )
}

export function nums(args: Val[], ev: Ev): number[] {
  const out: number[] = []
  eachNum(args, ev, (n) => out.push(n))
  return out
}

/** Flatten a range/array to a row-major list. */
export function flat(d: Value[][]): Value[] {
  return d.length === 1 ? d[0] : d.flat()
}

/** Optional numeric arg i (missing argument => 0 like Excel; absent => def). */
export function opt(a: Value[], i: number, def: number): number {
  if (a.length <= i) return def
  const n = toNum(a[i])
  if (n instanceof FormulaError) throw n
  return n
}

/** 2-D values of a range/array/scalar; unions throw #VALUE!. */
export function grid(v: Val, ev: Ev): Value[][] {
  if (v instanceof UnionV) throw ERR.VALUE
  // An argument that is itself an error (a deleted range, `#REF!`) is the result, not a one-cell range holding it.
  if (v instanceof FormulaError) throw v
  return ev.toArray(v)
}

export function sum(xs: number[]): number {
  let s = 0
  for (const x of xs) s += x
  return s
}

export function mean(xs: number[]): number {
  if (!xs.length) throw ERR.DIV0
  return sum(xs) / xs.length
}

export function variance(xs: number[], sample: boolean): number {
  const n = xs.length
  if (n < (sample ? 2 : 1)) throw ERR.DIV0
  const m = sum(xs) / n
  let ss = 0
  for (const x of xs) ss += (x - m) * (x - m)
  return ss / (sample ? n - 1 : n)
}

export function median(xs: number[]): number {
  return middle([...xs].sort((a, b) => a - b))
}

/** the median of numbers in order */
export function middle(s: number[]): number {
  if (!s.length) throw ERR.NUM
  const h = s.length >> 1
  return s.length & 1 ? s[h] : (s[h - 1] + s[h]) / 2
}

/** the numbers of an argument, smallest first. Those of a range formulas share are sorted once: read, not changed. */
export function sortedNums(a: Val, ev: Ev): number[] {
  if (!(a instanceof RangeV)) return nums([a], ev).sort((x, y) => x - y)
  const out: number[] = []
  const add = (v: Value) => {
    if (typeof v === 'number') out.push(v)
    else if (v instanceof FormulaError) throw v
  }
  const kept = ev.shared(a, add)
  const sorted = kept?.numbersSorted()
  if (sorted) return sorted
  kept?.list.forEach(add)
  return out.sort((x, y) => x - y)
}

/** how many of the numbers, in order, are below `x` (`upTo`: below it or it) */
export function below(s: number[], x: number, upTo = false): number {
  let lo = 0
  let hi = s.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (upTo ? s[mid] <= x : s[mid] < x) lo = mid + 1
    else hi = mid
  }
  return lo
}

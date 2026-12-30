/**
 * What a chart computes from its values: trend lines (ECMA-376 `c:trendline`, fitted by least squares as Excel's
 * LINEST and LOGEST do) and the lengths of error bars (`c:errBars`).
 */
import type { ErrorBars, Trendline } from './chart'

export interface Fit {
  at(x: number): number
  /** `y = …`, numbers written by `num` */
  equation(num: (v: number) => string): string
  r2: number
}

const SUPER = '⁰¹²³⁴⁵⁶⁷⁸⁹'

const mean = (v: readonly number[]) => v.reduce((a, b) => a + b, 0) / v.length

/**
 * The R² Excel's chart writes by a trend line (support.microsoft.com, "Changes to internal calculations of linear
 * trendlines in a chart", Excel 2104 on): the squared correlation of `y` and the values `fitted`, which with a free
 * intercept is the share of the spread explained. A linear one held at zero (`origin`) is measured from zero instead,
 * as LINEST does without a constant: Σfitted² / Σy².
 */
function determination(y: readonly number[], fitted: readonly number[], origin: boolean): number {
  const ym = origin ? 0 : mean(y)
  const zm = origin ? 0 : mean(fitted)
  let yz = 0
  let zz = 0
  let yy = 0
  for (let i = 0; i < y.length; i++) {
    const dy = y[i] - ym
    const dz = fitted[i] - zm
    yz += dy * dz
    zz += dz * dz
    yy += dy * dy
  }
  if (!yy) return 1
  if (origin) return zz / yy
  return zz ? (yz / zz) * (yz / yy) : 0
}

/**
 * The least squares solution of `columns · a = y` by Householder reflections, which keeps the digits that the normal
 * equations of a high polynomial lose; null where the columns do not determine it (fewer different x than terms).
 */
function solve(columns: Float64Array[], y: Float64Array): number[] | null {
  const n = y.length
  const k = columns.length
  if (n < k) return null
  const size = columns.map((c) => Math.sqrt(c.reduce((a, v) => a + v * v, 0)))
  for (let j = 0; j < k; j++) {
    const col = columns[j]
    let norm = 0
    for (let i = j; i < n; i++) norm += col[i] * col[i]
    norm = Math.sqrt(norm)
    if (!(norm > size[j] * 1e-10)) return null
    const alpha = col[j] > 0 ? -norm : norm
    const v = col.slice(j)
    v[0] -= alpha
    const vv = v.reduce((a, x) => a + x * x, 0)
    for (const target of [...columns.slice(j), y]) {
      let dot = 0
      for (let i = j; i < n; i++) dot += v[i - j] * target[i]
      const f = (2 * dot) / vv
      for (let i = j; i < n; i++) target[i] -= f * v[i - j]
    }
  }
  const a = new Array<number>(k).fill(0)
  for (let j = k - 1; j >= 0; j--) {
    let v = y[j]
    for (let i = j + 1; i < k; i++) v -= columns[i][j] * a[i]
    a[j] = v / columns[j][j]
  }
  return a.every(Number.isFinite) ? a : null
}

/** a polynomial of `order` through the points, its value at 0 held at `intercept` where one is given */
function polynomial(x: readonly number[], y: readonly number[], order: number, intercept?: number, origin = false): Fit | null {
  // fitted in t = (x - c) / h, which lies within -1…1; a fixed intercept holds it at c = 0
  let lo = Infinity
  let hi = -Infinity
  for (const v of x) (v < lo && (lo = v), v > hi && (hi = v))
  const c = intercept === undefined ? (lo + hi) / 2 : 0
  const h = Math.max(Math.abs(hi - c), Math.abs(lo - c)) || 1
  const first = intercept === undefined ? 0 : 1
  const columns: Float64Array[] = []
  for (let p = first; p <= order; p++) columns.push(Float64Array.from(x, (v) => ((v - c) / h) ** p))
  const a = solve(columns, Float64Array.from(y, (v) => v - (intercept ?? 0)))
  if (!a) return order > 1 ? polynomial(x, y, order - 1, intercept, origin) : null
  const at = (v: number) => {
    let s = 0
    for (let j = a.length - 1; j >= 0; j--) s = s * ((v - c) / h) + a[j]
    return (first ? s * ((v - c) / h) : s) + (intercept ?? 0)
  }
  // the coefficients in x itself, for the equation
  const terms = new Array<number>(order + 1).fill(0)
  terms[0] = intercept ?? 0
  a.forEach((coef, j) => {
    const p = j + first
    let binomial = 1
    for (let i = 0; i <= p; i++) {
      terms[i] += (coef / h ** p) * binomial * (-c) ** (p - i)
      binomial = (binomial * (p - i)) / (i + 1)
    }
  })
  return {
    at,
    r2: determination(y, x.map(at), origin),
    equation: (num) => {
      let out = ''
      for (let p = order; p >= 0; p--) {
        const v = terms[p]
        if (!v && (out || p)) continue
        const sign = out ? (v < 0 ? ' - ' : ' + ') : v < 0 ? '-' : ''
        out += `${sign}${num(Math.abs(v))}${p ? `x${p > 1 ? SUPER[p] : ''}` : ''}`
      }
      return `y = ${out}`
    },
  }
}

/**
 * The curve of a trend line through the points (`x`, `y`); null where it has none: a logarithm of x, or a power or
 * exponential curve through values of zero or less, which Excel does not draw either.
 */
export function fitTrend(t: Trendline, x: readonly number[], y: readonly number[]): Fit | null {
  if (x.length < 2) return null
  if (t.type === 'linear' || t.type === 'poly') return polynomial(x, y, t.type === 'linear' ? 1 : Math.min(t.order, x.length - 1), t.intercept, t.type === 'linear' && t.intercept === 0)
  const logX = t.type === 'log' || t.type === 'power'
  const logY = t.type === 'exp' || t.type === 'power'
  if ((logX && x.some((v) => v <= 0)) || (logY && y.some((v) => v <= 0))) return null
  const intercept = t.type === 'exp' && t.intercept !== undefined ? t.intercept : undefined
  if (intercept !== undefined && intercept <= 0) return null
  const u = logX ? x.map(Math.log) : x
  const v = logY ? y.map(Math.log) : y
  const line = polynomial(u, v, 1, intercept === undefined ? undefined : Math.log(intercept))
  if (!line) return null
  const b0 = line.at(0)
  const b1 = line.at(1) - b0
  const a = logY ? Math.exp(b0) : b0
  return {
    at: (at) => {
      const got = line.at(logX ? Math.log(Math.max(at, 1e-12)) : at)
      return logY ? Math.exp(got) : got
    },
    // Excel's R² of a curve fitted through logarithms is that of the logarithms
    r2: line.r2,
    equation: (num) => {
      const add = (v: number) => `${v < 0 ? '-' : '+'} ${num(Math.abs(v))}`
      if (t.type === 'log') return `y = ${num(b1)}ln(x) ${add(a)}`
      // x as large as a date serial can put the factor past what a double holds: it is written in the exponent then
      const held = Number.isFinite(a) && a !== 0
      if (t.type === 'exp') return held ? `y = ${num(a)}e^(${num(b1)}x)` : `y = e^(${num(b1)}x ${add(b0)})`
      return held ? `y = ${num(a)}x^${num(b1)}` : `y = e^(${num(b1)}ln(x) ${add(b0)})`
    },
  }
}

/** the moving average over `period` points, from the point that completes the first of them */
export function movingAverage(x: readonly number[], y: readonly (number | null)[], period: number): { x: number; y: number }[] {
  const out: { x: number; y: number }[] = []
  let sum = 0
  let count = 0
  for (let i = 0; i < y.length; i++) {
    const v = y[i]
    const gone = i >= period ? y[i - period] : null
    if (v !== null) (sum += v), count++
    if (gone !== null) (sum -= gone), count--
    if (i >= period - 1 && count) out.push({ x: x[i], y: sum / count })
  }
  return out
}

/**
 * The error bar of each value: the value it stands at and how far it reaches below and above. A bar of standard
 * deviations stands at the mean of the series, as Excel draws it; the others at their points.
 */
export function errorLengths(e: ErrorBars, values: readonly (number | null)[]): ({ at?: number; minus: number; plus: number } | null)[] {
  const known = values.filter((v): v is number => v !== null)
  const m = known.length ? mean(known) : 0
  const sd = known.length > 1 ? Math.sqrt(known.reduce((a, v) => a + (v - m) ** 2, 0) / (known.length - 1)) : 0
  const length = (v: number, custom: (number | null)[] | undefined, k: number) => {
    const d =
      e.kind === 'cust' ? (custom?.[custom.length === 1 ? 0 : k] ?? 0)
      : e.kind === 'percentage' ? (Math.abs(v) * e.value) / 100
      : e.kind === 'stdDev' ? e.value * sd
      : e.kind === 'stdErr' ? sd / Math.sqrt(known.length || 1)
      : e.value
    return Number.isFinite(d) ? Math.abs(d) : 0
  }
  return values.map((v, k) =>
    v === null
      ? null
      : {
          ...(e.kind === 'stdDev' ? { at: m } : {}),
          minus: e.side === 'plus' ? 0 : length(v, e.minus, k),
          plus: e.side === 'minus' ? 0 : length(v, e.plus, k),
        },
  )
}

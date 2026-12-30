/** AutoFilter (Excel 97-2003) and AutoFilter12 (the value lists and more of Excel 2007 and later): [MS-XLS] 2.4.6, 2.4.7. */
import { type ColumnFilter, type Comparison, NOT_BLANK } from '../autofilter'
import { latin1 } from './biff'

const OPS = ['lessThan', 'equal', 'lessThanOrEqual', 'greaterThan', 'notEqual', 'greaterThanOrEqual'] as const
const DYNAMIC: Record<number, string> = {
  1: 'aboveAverage', 2: 'belowAverage', 8: 'tomorrow', 9: 'today', 10: 'yesterday', 11: 'nextWeek', 12: 'thisWeek', 13: 'lastWeek', 14: 'nextMonth',
  15: 'thisMonth', 16: 'lastMonth', 17: 'nextQuarter', 18: 'thisQuarter', 19: 'lastQuarter', 20: 'nextYear', 21: 'thisYear', 22: 'lastYear', 23: 'yearToDate',
}
for (let k = 0; k < 4; k++) DYNAMIC[24 + k] = `Q${k + 1}`
for (let k = 0; k < 12; k++) DYNAMIC[28 + k] = `M${k + 1}`

/** what one `AFDOper` asks: a comparison (`text`: with a string that stands for itself), or blank cells or all others */
type Oper = (Comparison & { text?: string; str?: string }) | 'blank' | 'nonBlank' | undefined

const utf16 = new TextDecoder('utf-16le')

/** the string after an oper, and where it ends */
function string(b: Uint8Array, p: number, cch: number, b8: boolean, text8: (b: Uint8Array) => string): [string, number] {
  if (!b8) return [text8(b.subarray(p, p + cch)), p + cch]
  const high = b[p] & 1
  const end = p + 1 + cch * (high ? 2 : 1)
  return [high ? utf16.decode(b.subarray(p + 1, end)) : latin1(b.subarray(p + 1, end)), end]
}

/** the 10 bytes of an oper at `p`; `cch`: where in them the length of its string is */
function oper(v: DataView, p: number, str: (cch: number) => string, cch: number): Oper {
  const vt = v.getUint8(p)
  const op = OPS[v.getUint8(p + 1) - 1]
  if (vt === 0x0c) return 'blank'
  if (vt === 0x0e) return 'nonBlank'
  if (vt === 0 || !op) return undefined
  if (vt === 0x06) {
    const val = str(v.getUint8(p + cch))
    // (with `*` or `?` it is a pattern, as SpreadsheetML reads it)
    return { op, val, str: val, ...(/[*?]/.test(val) ? {} : { text: val }) }
  }
  if (vt === 0x02) {
    const rk = v.getInt32(p + 2, true)
    const f = new DataView(new ArrayBuffer(8))
    f.setInt32(4, rk & ~3, true)
    const n = rk & 2 ? rk >> 2 : f.getFloat64(0, true)
    return { op, val: String(rk & 1 ? n / 100 : n) }
  }
  if (vt === 0x04) return { op, val: String(v.getFloat64(p + 2, true)) }
  if (vt === 0x08 && !v.getUint8(p + 3)) return { op, val: v.getUint8(p + 2) ? 'TRUE' : 'FALSE' }
  return undefined
}

/** comparisons as one column's criterion; undefined when SpreadsheetML cannot say them together */
function criterion(opers: Oper[], and: boolean): ColumnFilter | undefined {
  if (!opers.length || opers.some((o) => !o)) return undefined
  // more than two are a list of values, which has no patterns: a `*` in one is a `*`
  if (opers.length > 2 && !and && opers.every((o) => o === 'blank' || (typeof o === 'object' && o.op === 'equal' && o.str !== undefined)))
    return { values: opers.flatMap((o) => (typeof o === 'object' ? [o.str!] : [])), blank: opers.includes('blank') }
  // any number of values and blanks, one or the other of them
  if ((!and || opers.length === 1) && opers.every((o) => o === 'blank' || (typeof o === 'object' && o.op === 'equal' && o.text !== undefined))) {
    const values = opers.flatMap((o) => (typeof o === 'object' ? [o.text!] : []))
    return { values, blank: opers.includes('blank') }
  }
  if (opers.length === 1 && opers[0] === 'nonBlank') return NOT_BLANK
  if (opers.length > 2 || opers.some((o) => typeof o !== 'object')) return undefined
  return { custom: (opers as Comparison[]).map(({ op, val }) => ({ op, val })), and }
}

export interface XlsColumnFilter {
  /** the column: by its place in the filter (AutoFilter), or on the sheet (AutoFilter12) */
  entry?: number
  col?: number
  filter?: ColumnFilter
}

/** an `AutoFilter` record's data */
export function readAutoFilter(b: Uint8Array, b8: boolean, text8: (b: Uint8Array) => string): XlsColumnFilter | undefined {
  if (b.length < 24) return undefined
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength)
  const entry = v.getUint16(0, true)
  const bits = v.getUint16(2, true)
  if (bits & 0x10) return { entry, filter: { n: bits >> 7, top: !!(bits & 0x20), percent: !!(bits & 0x40) } }
  let at = 24
  const str = (cch: number) => {
    const [s, end] = string(b, at, cch, b8, text8)
    at = end
    return s
  }
  const opers = [oper(v, 4, str, 6), oper(v, 14, str, 6)].filter((_, i) => v.getUint8(4 + i * 10) !== 0)
  return { entry, filter: criterion(opers, !(bits & 3)) }
}

/** an `AutoFilter12` record's data, with that of the `ContinueFrt12` records after it (their headers left out) */
export function readAutoFilter12(b: Uint8Array, more: Uint8Array[], b8: boolean, text8: (b: Uint8Array) => string): XlsColumnFilter | undefined {
  if (b.length < 44) return undefined
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength)
  // (the filter of a table, or of a custom view, is not the sheet's)
  if (v.getUint32(40, true) !== 0xffffffff || b.subarray(44, 60).some((x) => x)) return undefined
  const col = v.getUint16(8, true) + v.getUint16(12, true)
  const ft = v.getUint32(18, true)
  if (ft) return { col }
  const cft = v.getUint32(22, true)
  if (cft) return { col, filter: DYNAMIC[cft] ? { dynamic: DYNAMIC[cft] } : undefined }
  const criteria = v.getUint32(26, true)
  const groups = v.getUint32(30, true)
  if (criteria + groups !== more.length) return { col }
  const opers: Oper[] = []
  const dates: number[][] = []
  more.forEach((c, i) => {
    const w = new DataView(c.buffer, c.byteOffset, c.byteLength)
    if (i < criteria) {
      if (c.length < 10) return opers.push(undefined)
      opers.push(oper(w, 0, (cch) => string(c, 10, cch, b8, text8)[0], 2))
    } else if (c.length >= 24) {
      const d = [w.getUint16(0, true), w.getUint16(2, true), w.getUint32(4, true), w.getUint16(8, true), w.getUint16(10, true), w.getUint16(12, true)]
      const n = w.getUint32(20, true)
      if (n < 6) dates.push(d.slice(0, n + 1))
    }
    return 0
  })
  if (!dates.length) return { col, filter: criterion(opers, false) }
  // dates stand beside values only
  const f = opers.length ? criterion(opers, false) : { values: [] }
  return { col, filter: f && 'values' in f && dates.length === groups ? { ...f, dates } : undefined }
}

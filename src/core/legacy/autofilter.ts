/** The conditions of a converted file's AutoFilter, as SpreadsheetML's `<filterColumn>` elements say them. */
import { escAttr } from '../raw'

export interface Comparison {
  op: 'equal' | 'notEqual' | 'greaterThan' | 'greaterThanOrEqual' | 'lessThan' | 'lessThanOrEqual'
  /** `equal` and `notEqual` take wildcards (`*`, `?`, `~` before one that stands for itself) */
  val: string
}

export type ColumnFilter =
  /** the values whose rows show, by what the cells show (`blank`: empty cells too), and dates by year, month, day… */
  | { values: string[]; blank?: boolean; dates?: number[][] }
  /** one or two comparisons */
  | { custom: Comparison[]; and?: boolean }
  /** the first or last `n` numbers, or per cent of them; `at`: the last of those numbers */
  | { n: number; top: boolean; percent: boolean; at?: number }
  /** above or below average, a month, a quarter, a day relative to today… */
  | { dynamic: string; val?: number }

/** every cell that holds something */
export const NOT_BLANK: ColumnFilter = { custom: [{ op: 'notEqual', val: ' ' }] }

/** a text that a comparison takes as it is, not as a pattern */
export const literal = (s: string) => s.replace(/[~*?]/g, '~$&')

const DATE_PARTS = ['year', 'month', 'day', 'hour', 'minute', 'second']

function columnXml(id: number, f: ColumnFilter): string {
  let x: string
  if ('values' in f)
    x =
      `<filters${f.blank ? ' blank="1"' : ''}>${f.values.map((v) => `<filter val="${escAttr(v)}"/>`).join('')}` +
      (f.dates ?? [])
        .map((d) => `<dateGroupItem${d.map((n, i) => ` ${DATE_PARTS[i]}="${n}"`).join('')} dateTimeGrouping="${DATE_PARTS[d.length - 1]}"/>`)
        .join('') +
      '</filters>'
  else if ('custom' in f)
    x = `<customFilters${f.and && f.custom.length > 1 ? ' and="1"' : ''}>${f.custom
      .map((c) => `<customFilter${c.op === 'equal' ? '' : ` operator="${c.op}"`} val="${escAttr(c.val)}"/>`)
      .join('')}</customFilters>`
  else if ('n' in f) x = `<top10${f.top ? '' : ' top="0"'}${f.percent ? ' percent="1"' : ''} val="${f.n}"${f.at === undefined ? '' : ` filterVal="${f.at}"`}/>`
  else x = `<dynamicFilter type="${f.dynamic}"${f.val === undefined ? '' : ` val="${f.val}"`}/>`
  return `<filterColumn colId="${id}">${x}</filterColumn>`
}

/** `<autoFilter>` over `ref`, with the criteria of its columns (by their place in it) */
export function autoFilterXml(ref: string, columns: Map<number, ColumnFilter>): string {
  const inner = [...columns].sort((a, b) => a[0] - b[0]).map(([id, f]) => columnXml(id, f)).join('')
  return inner ? `<autoFilter ref="${ref}">${inner}</autoFilter>` : `<autoFilter ref="${ref}"/>`
}

const asksNumbers = (f: ColumnFilter) => ('n' in f && f.at === undefined) || ('dynamic' in f && f.val === undefined && /Average$/.test(f.dynamic))

/**
 * Puts into the columns what a top 10 or an average asks of their numbers, which the file does not say. `numbers` reads
 * those of the columns named, all in one pass over the sheet.
 */
export function addLimits(columns: Map<number, ColumnFilter>, numbers: (ids: Set<number>) => Map<number, number[]>) {
  const ids = new Set([...columns].filter(([, f]) => asksNumbers(f)).map(([id]) => id))
  if (!ids.size) return
  const found = numbers(ids)
  for (const id of ids) {
    const f = columns.get(id)!
    const all = found.get(id)
    if (!all?.length) continue
    if ('n' in f) {
      all.sort((a, b) => (f.top ? b - a : a - b))
      const count = f.percent ? Math.floor((all.length * f.n) / 100) : f.n
      columns.set(id, { ...f, at: all[Math.max(1, Math.min(count, all.length)) - 1] })
    } else if ('dynamic' in f) columns.set(id, { ...f, val: all.reduce((a, b) => a + b, 0) / all.length })
  }
}

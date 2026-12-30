/** The conditions of a database range's `table:filter` (ODF 1.3 part 3, 9.5) as those of an AutoFilter's columns. */
import { type ColumnFilter, type Comparison, literal, NOT_BLANK } from '../autofilter'
import { child, children, type ONode } from './common'

/** conditions as SpreadsheetML can hold them: per column of the range, and whether something of the filter is not in them */
export interface OdsFilter {
  columns: Map<number, ColumnFilter>
  lost: boolean
}

const COMPARE: Record<string, Comparison['op']> = { '<': 'lessThan', '>': 'greaterThan', '<=': 'lessThanOrEqual', '>=': 'greaterThanOrEqual', '!=': 'notEqual' }
const PATTERN: Record<string, [Comparison['op'], string, string]> = {
  begins: ['equal', '', '*'], 'does-not-begin-with': ['notEqual', '', '*'], ends: ['equal', '*', ''], 'does-not-end-with': ['notEqual', '*', ''],
  contains: ['equal', '*', '*'], 'does-not-contain': ['notEqual', '*', '*'],
}

/** a regular expression that says no more than a pattern of `*` can: a text, anchored or not, with `.*` for any run of characters */
function wildcards(re: string): string | undefined {
  const parts = re.replace(/^\^/, '').replace(/\$$/, '').split('.*')
  if (!parts.every((p) => /^(?:[^\\^$.|?*+()[\]{}]|\\[\\^$.|?*+()[\]{}])*$/.test(p))) return undefined
  return parts.map((p) => literal(p.replace(/\\(.)/g, '$1'))).join('*')
}

/** one `table:filter-condition` */
function condition(c: ONode): ColumnFilter | undefined {
  const op = c.attrs['table:operator'] ?? ''
  const val = c.attrs['table:value'] ?? ''
  const numeric = c.attrs['table:data-type'] === 'number' && val.trim() !== '' && Number.isFinite(Number(val))
  // (by the color of the text or of the background)
  if (/color/.test(c.attrs['table:data-type'] ?? '')) return undefined
  if (op === '=') {
    const items = children(c, 'table:filter-set-item').map((i) => i.attrs['table:value'] ?? '')
    if (items.length) return { values: items.filter((v) => v !== ''), blank: items.includes('') }
    return numeric ? { custom: [{ op: 'equal', val }] } : val === '' ? { values: [], blank: true } : { values: [val] }
  }
  if (op === 'empty') return { values: [], blank: true }
  if (op === '!empty') return NOT_BLANK
  if (Object.hasOwn(COMPARE, op)) return { custom: [{ op: COMPARE[op], val: op === '!=' && !numeric ? literal(val) : val }] }
  if (Object.hasOwn(PATTERN, op)) {
    const [o, before, after] = PATTERN[op]
    return { custom: [{ op: o, val: before + literal(val) + after }] }
  }
  if (op === 'match' || op === '!match') {
    const w = wildcards(val)
    return w === undefined ? undefined : { custom: [{ op: op === 'match' ? 'equal' : 'notEqual', val: w }] }
  }
  const top = /^(top|bottom) (values|percent)$/.exec(op)
  const n = Number(val)
  return top && Number.isInteger(n) && n >= 1 && n <= 500 ? { n, top: top[1] === 'top', percent: top[2] === 'percent' } : undefined
}

/** two criteria of one column that both hold, or either one */
function join(list: (ColumnFilter | undefined)[], and: boolean): ColumnFilter | undefined {
  if (list.length === 1) return list[0]
  if (!and && list.every((f) => f && 'values' in f)) {
    const all = list as Extract<ColumnFilter, { values: string[] }>[]
    return { values: all.flatMap((f) => f.values), blank: all.some((f) => f.blank) }
  }
  if (list.length !== 2) return undefined
  const custom: Comparison[] = []
  for (const f of list) {
    if (!f) return undefined
    if ('custom' in f && f.custom.length === 1) custom.push(f.custom[0])
    else if ('values' in f && f.values.length === 1 && !f.blank) custom.push({ op: 'equal', val: literal(f.values[0]) })
    else return undefined
  }
  return { custom, and }
}

/**
 * The criteria of the columns: a `<filterColumn>` each, which all hold at once. So conditions of different columns can
 * only be joined by "and"; `width`: the columns of the range.
 */
export function odsFilter(filter: ONode, width: number): OdsFilter {
  const out: OdsFilter = { columns: new Map(), lost: false }
  /** what has to hold of one column, each a condition or an either-or of some */
  const columns = new Map<number, (ColumnFilter | undefined)[]>()
  const fieldOf = (c: ONode) => Number(c.attrs['table:field-number'])
  const all = (n: ONode, depth: number) => {
    for (const k of children(n)) {
      if (depth > 32) out.lost = true
      else if (k.name === 'table:filter-and') all(k, depth + 1)
      else if (k.name === 'table:filter-or' || k.name === 'table:filter-condition') {
        const either = k.name === 'table:filter-or' ? children(k) : [k]
        const id = either.length ? fieldOf(either[0]) : NaN
        // (either of two columns, or an "and" inside an "or", is not a criterion of a column)
        if (!(id >= 0 && id < width) || either.some((c) => c.name !== 'table:filter-condition' || fieldOf(c) !== id)) out.lost = true
        else {
          let list = columns.get(id)
          if (!list) columns.set(id, (list = []))
          list.push(join(either.map(condition), false))
        }
      }
    }
  }
  all(filter, 0)
  for (const [id, list] of columns) {
    const f = join(list, true)
    if (f) out.columns.set(id, f)
    else out.lost = true
  }
  return out
}

/** the filter of a database range, when it has one */
export const filterOf = (db: ONode, width: number): OdsFilter | undefined => {
  const f = child(db, 'table:filter')
  return f && odsFilter(f, width)
}

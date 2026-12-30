/**
 * The series a fill continues beyond numbers (Excel's own lists and its month steps): the names of days and months,
 * quarters, ordinals, and dates that are whole months apart.
 */
import { daysInMonth, serialToYmd, ymdToSerial } from './formula/dates'

/** English names, which every fill knows (short before long, as `May` is both) */
const ENGLISH = [
  ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'],
  ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
  ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
]

/** the names of the days and months in the language `tag`, for a fill to carry (`names` of the operation); undefined for English, and for a tag that is none */
export function seriesNames(tag: string | undefined): string[][] | undefined {
  if (!tag || /^en\b/i.test(tag)) return undefined
  try {
    const of = (n: number, opts: Intl.DateTimeFormatOptions, day: (i: number) => number) => {
      const f = new Intl.DateTimeFormat(tag, { ...opts, timeZone: 'UTC', calendar: 'gregory' })
      return Array.from({ length: n }, (_, i) => f.format(day(i)))
    }
    // (1 January 2023 is a Sunday)
    const day = (i: number) => Date.UTC(2023, 0, i + 1)
    const month = (i: number) => Date.UTC(2023, i, 1)
    return [of(7, { weekday: 'short' }, day), of(7, { weekday: 'long' }, day), of(12, { month: 'short' }, month), of(12, { month: 'long' }, month)]
  } catch {
    return undefined
  }
}

/** a name without the dot of its abbreviation ("janv."), which people leave out */
const undotted = (name: string) => name.replace(/\.$/, '')
const mod = (n: number, by: number) => ((n % by) + by) % by

/** one letter of an alphabet: what people write for themselves (Y, N, a grade). A Chinese or Korean character is a word */
const LETTER = /^[\p{Lu}\p{Ll}\p{Script=Arabic}\p{Script=Hebrew}]$/u

/**
 * Not the name of a day or a month: what reads as a number (`11`, the short month of Lithuanian and Bulgarian), as a
 * label with one (`P1`, `M11`, unlike `Tháng 11` or `11月`), or as a single letter (the short days of Estonian).
 */
const noName = (key: string): boolean => !/\p{L}/u.test(key) || (/\d$/.test(key) && (key.match(/\p{L}/gu)?.length ?? 0) < 3) || LETTER.test(key)

/** a name → the lists it is in, and its place there; the lists an operation brings (a language's, a peer's, a host's: checked) before the English ones */
export type NameIndex = Map<string, { list: string[]; i: number }[]>
export function nameIndex(given: unknown): NameIndex {
  const ok = (l: unknown): l is string[] => {
    if (!Array.isArray(l) || l.length < 2 || l.length > 12 || !l.every((x) => typeof x === 'string' && x.length > 0 && x.length <= 40)) return false
    const keys = l.map((x: string) => undotted(x).toLowerCase())
    return new Set(keys).size === l.length && !keys.some(noName)
  }
  const out: NameIndex = new Map()
  for (const list of [...(Array.isArray(given) ? given.slice(0, 8).filter(ok) : []), ...ENGLISH])
    list.forEach((name, i) => {
      for (const key of new Set([name.toLowerCase(), undotted(name).toLowerCase()])) out.set(key, [...(out.get(key) ?? []), { list, i }])
    })
  return out
}

/** `name` in the case `like` is written in: all small, all capitals, or its first letter a capital */
function inCaseOf(like: string, name: string): string {
  const [low, up] = [like.toLowerCase(), like.toUpperCase()]
  if (like === low) return like === up ? name : name.toLowerCase()
  if (like === up) return name.toUpperCase()
  return like[0] === low[0] ? name : name[0].toUpperCase() + name.slice(1)
}

/**
 * Places on a circle of `n` (December is followed by January), at even steps: the place `k` steps after the last.
 * `repeat` when the steps are uneven, or none: Excel then repeats the cells.
 */
function around(at: number[], n: number, write: (i: number) => string): Next {
  const step = at.length > 1 ? mod(at[1] - at[0], n) : 1
  if (!step || at.some((x, i) => i > 1 && mod(x - at[i - 1], n) !== step)) return 'repeat'
  return (k) => write(mod(at[at.length - 1] + step * k, n))
}

/** the text `k` cells after the source, or that the source is repeated */
export type Next = ((k: number) => string) | 'repeat'

const QUARTERS = [
  // Q1, Qtr 1, Quarter 1, Q1 2026, Q1/26, Q1 FY26
  /^(?<a>(?:q|qtr|quarter) ?)(?<q>[1-4])(?:(?<b>[ /.'’_-]{1,3}(?:[fc]y ?)?)(?<y>\d{4}|\d\d))?(?<c>)$/i,
  // 2026 Q1, 2026Q1, FY26-Q1
  /^(?<a>(?:[fc]y ?)?)(?<y>\d{4}|\d\d)(?<b>[ /._-]{0,3}(?:q|qtr|quarter) ?)(?<q>[1-4])(?<c>)$/i,
  // 1Q, 1Q26, 1Q 2026
  /^(?<a>)(?<q>[1-4])(?<b>q(?:tr)?)(?:(?<c>[ /.'’_-]{0,3})(?<y>\d{4}|\d\d))?$/i,
]

/** two digits after a dot, a hyphen or an underscore number a question or a part (`Q1.01`, `Q1-10`): a year has four there, or says it is one (`Q1-FY26`, `Q1-'26`) */
const partNumber = (g: Record<string, string | undefined>) => {
  const between = (g.b ?? '') + (g.c ?? '')
  return g.y?.length === 2 && /[._-]/.test(between) && !/['’]|[fc]y/i.test((g.a ?? '') + between)
}

/** quarters: after the fourth the first, of the next year when they say one */
function quarters(texts: string[]): Next | null {
  for (const re of QUARTERS) {
    const first = re.exec(texts[0])?.groups
    if (!first || partNumber(first)) continue
    const { a, b = '', c = '', y } = first
    const at: number[] = []
    for (const t of texts) {
      const g = re.exec(t)?.groups
      if (!g || g.a !== a || (g.b ?? '') !== b || (g.c ?? '') !== c || g.y?.length !== y?.length) return null
      at.push(Number(g.y ?? 0) * 4 + Number(g.q) - 1)
    }
    const digits = y?.length ?? 0
    return around(at, 4 * 10 ** digits, (i) => {
      const [q, year] = [String((i % 4) + 1), digits ? String(Math.floor(i / 4)).padStart(digits, '0') : '']
      return re === QUARTERS[0] ? a + q + b + year : re === QUARTERS[1] ? a + year + b + q : q + b + c + year
    })
  }
  return null
}

/** the letters after a number in English: 1st, 2nd, 3rd, 4th, 11th */
const ordinal = (n: number) => (n % 100 > 10 && n % 100 < 14 ? 'th' : (['th', 'st', 'nd', 'rd'][n % 10] ?? 'th'))

/** ordinals (1st, 2nd): they count on, at the step they have (down to 0th, and up again, as text with a number does) */
function ordinals(texts: string[]): Next | null {
  const at: number[] = []
  for (const t of texts) {
    const m = /^([1-9]\d{0,14})(st|nd|rd|th)$/i.exec(t)
    if (!m || m[2].toLowerCase() !== ordinal(Number(m[1]))) return null
    at.push(Number(m[1]))
  }
  const step = at.length > 1 ? at[1] - at[0] : 1
  if (!step || at.some((n, i) => i > 1 && n - at[i - 1] !== step)) return 'repeat'
  return (k) => {
    const n = Math.abs(at[at.length - 1] + step * k)
    return n + inCaseOf(texts[0], ordinal(n))
  }
}

/** how texts go on when they are names of days or months, quarters or ordinals; null: they are none of these */
export function textSeries(texts: string[], names: NameIndex): Next | null {
  const found = texts.map((t) => (t.length <= 40 ? names.get(t.toLowerCase()) : undefined))
  // (a list that has them all: `April, May` are of the long names)
  for (const { list } of found[0] ?? []) {
    const at = found.map((f) => f?.find((x) => x.list === list)?.i ?? -1)
    if (at.includes(-1)) continue
    const bare = texts.some((t, j) => !t.endsWith('.') && list[at[j]].endsWith('.'))
    return around(at, list.length, (i) => inCaseOf(texts[0], bare ? undotted(list[i]) : list[i]))
  }
  return quarters(texts) ?? ordinals(texts)
}

/** the last day a sheet can show, 31 December 9999 (1900 or 1904 days) */
const lastDay = () => ymdToSerial(9999, 12, 31)

/**
 * Dates the same number of months apart, all on the same day of the month (which they keep: 28 Feb of two years, then
 * 28 Feb of a leap year), or else all on the last one: the serial `k`
 * steps after the last (null past the days there are). null: no such dates. In the date system set (`setDate1904`).
 */
export function monthSeries(serials: number[]): ((k: number) => number | null) | null {
  if (serials.length < 2) return null
  const time = serials[0] - Math.floor(serials[0])
  if (serials.some((n) => n < 1 || Math.abs(n - Math.floor(n) - time) > 1e-6)) return null
  const days = serials.map((n) => serialToYmd(n))
  const month = days.map((p) => p.y * 12 + p.m - 1)
  const step = month[1] - month[0]
  if (!step || month.some((m, i) => i > 1 && m - month[i - 1] !== step)) return null
  const ends = days.some((p) => p.d !== days[0].d)
  if (ends && days.some((p) => p.d !== daysInMonth(p.y, p.m))) return null
  return (k) => {
    const m = month[month.length - 1] + step * k
    const [y, of] = [Math.floor(m / 12), mod(m, 12) + 1]
    // (the 30th of February is its last day, and the 30th again in March)
    const n = y < 1900 || y > 9999 ? -1 : ymdToSerial(y, of, ends ? daysInMonth(y, of) : Math.min(days[0].d, daysInMonth(y, of)))
    return n < 1 || n > lastDay() ? null : n + time
  }
}

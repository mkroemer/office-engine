/**
 * OpenDocument data styles (number:number-style, currency-style, percentage-style, date-style, time-style,
 * boolean-style, text-style, with their style:map conditions) → Excel number format codes.
 */
import { children, textContent, type OdfStyles, type ONode } from './common'
import { dict } from '../../dict'
import { serialToYmd } from '../../xlsx/formula/dates'
import { lcidOf } from '../rtf/lang'

/**
 * What a code cannot ask of a value, told of the one in the cell: Excel has no code for decimals that show only when
 * there are any (without a lone point), for the sign of "the document's currency", for a quarter or a week. What is
 * told must not make another value show wrongly later: a whole number gets General, which shows any number in full,
 * and a quarter or a week is written for the dates it is true for only (`period`).
 */
export interface FormatFacts {
  whole?: boolean
  /** ISO code of the cell's currency */
  currency?: string
  /** the quarter and week of the date, and the serial numbers it holds from and up to (not included) */
  period?: { quarter: number; week: number; from: number; to: number }
}

/** what of `FormatFacts` the codes of a style ask */
export interface FormatNeeds {
  /** decimals that show only when there are any */
  decimals?: boolean
  currency?: boolean
  quarter?: boolean
  week?: boolean
  /** weeks as they are counted in the US (from Sunday, the first of January in week 1), not by ISO 8601 */
  usWeeks?: boolean
}

/** the data style and the ones its conditions apply */
function withMaps(styles: OdfStyles, el: ONode): ONode[] {
  return [el, ...children(el, 'style:map').flatMap((m) => styles.dataStyles.get(m.attrs['style:apply-style-name']) ?? [])]
}

/** the language and country a data style is in, else those of the document's cells */
function localeOf(styles: OdfStyles, el: ONode): { language?: string; country?: string } {
  const own = el.attrs['number:language']
  if (own) return { language: own, country: el.attrs['number:country'] }
  const tp = styles.props('table-cell', 'Default')['style:text-properties']
  return { language: tp?.['fo:language'], country: tp?.['fo:country'] }
}

export function formatNeeds(styles: OdfStyles, name: string | undefined): FormatNeeds | undefined {
  const el = name ? styles.dataStyles.get(name) : undefined
  if (!el) return undefined
  const needs: FormatNeeds = {}
  for (const s of withMaps(styles, el))
    for (const k of children(s)) {
      if (k.name === 'number:number') {
        const { most, least } = places(k)
        if (most && !least && k.attrs['number:decimal-replacement'] === undefined) needs.decimals = true
      } else if (k.name === 'number:currency-symbol' && !textContent(k).trim()) needs.currency = true
      else if (k.name === 'number:quarter') needs.quarter = true
      else if (k.name === 'number:week-of-year') {
        needs.week = true
        const { language, country } = localeOf(styles, s)
        needs.usWeeks = language === 'en' && country === 'US'
      }
    }
  return Object.keys(needs).length ? needs : undefined
}

/** the facts of a value: a number or a date's serial number */
export function formatFacts(needs: FormatNeeds, value: number, date1904: boolean, currency?: string): FormatFacts {
  const facts: FormatFacts = {}
  // (General writes a number of twelve digits or more as a power of ten)
  if (needs.decimals && Number.isInteger(value) && Math.abs(value) < 1e11) facts.whole = true
  if (needs.currency && currency) facts.currency = currency
  // (before March 1900 the serial numbers of the 1900 date system are not days apart)
  if ((needs.quarter || needs.week) && value >= (date1904 ? 0 : 61) && value < 2958466) facts.period = periodOf(needs, value, date1904)
  return facts
}

const DAY = 86_400_000

/** the quarter and the week of a date, and the days both (those the style shows) stay what they are */
function periodOf(needs: FormatNeeds, serial: number, date1904: boolean): FormatFacts['period'] {
  const { y, m, d } = serialToYmd(serial, date1904)
  const ms = Date.UTC(y, m - 1, d)
  const quarter = Math.ceil(m / 3)
  const day = new Date(ms).getUTCDay()
  const us = !!needs.usWeeks
  // ISO 8601: weeks from Monday, each of the year its Thursday is in; US: from Sunday, cut at the ends of the year
  const start = ms - (us ? day : (day + 6) % 7) * DAY
  const year = new Date(us ? ms : start + 3 * DAY).getUTCFullYear()
  const first = Date.UTC(year, 0, 1)
  const week = us ? 1 + Math.floor(((ms - first) / DAY + new Date(first).getUTCDay()) / 7) : 1 + Math.floor((start + 3 * DAY - first) / (7 * DAY))
  let from = -Infinity
  let to = Infinity
  if (needs.quarter) [from, to] = [Date.UTC(y, quarter * 3 - 3, 1), Date.UTC(y, quarter * 3, 1)]
  if (needs.week) {
    from = Math.max(from, us ? Math.max(start, first) : start)
    to = Math.min(to, us ? Math.min(start + 7 * DAY, Date.UTC(year + 1, 0, 1)) : start + 7 * DAY)
  }
  const at = Math.floor(serial)
  return { quarter, week, from: at - (ms - from) / DAY, to: at + (to - ms) / DAY }
}

/** the currency of a country, for a style that says "the currency of this language and country" */
const COUNTRY: Record<string, string> = dict({
  US: 'USD', GB: 'GBP', JP: 'JPY', CN: 'CNY', IN: 'INR', KR: 'KRW', RU: 'RUB', VN: 'VND', CH: 'CHF', CA: 'CAD', AU: 'AUD', NZ: 'NZD',
  BR: 'BRL', MX: 'MXN', SE: 'SEK', NO: 'NOK', DK: 'DKK', PL: 'PLN', CZ: 'CZK', HU: 'HUF', TR: 'TRY', IL: 'ILS', ZA: 'ZAR', HK: 'HKD',
  SG: 'SGD', TW: 'TWD', TH: 'THB', UA: 'UAH',
  ...Object.fromEntries('AT BE CY DE EE ES FI FR GR HR IE IT LT LU LV MT NL PT SI SK'.split(' ').map((c) => [c, 'EUR'])),
})

/** how many decimals a number:number shows at most and at least (none of either: as many as the value has) */
function places(n: ONode): { most: number; least: number } {
  const min = n.attrs['loext:min-decimal-places'] ?? n.attrs['number:min-decimal-places']
  // (LibreOffice gives only the least when that is also the most)
  const most = Math.min(int(n.attrs['number:decimal-places'] ?? min), 30)
  return { most, least: Math.min(int(min, most), most) }
}

/** Excel's named format colors */
const COLOR: Record<string, string> = dict({
  '000000': 'Black',
  FFFFFF: 'White',
  FF0000: 'Red',
  '00FF00': 'Green',
  '0000FF': 'Blue',
  FFFF00: 'Yellow',
  FF00FF: 'Magenta',
  '00FFFF': 'Cyan',
})

const flag = (v: string | undefined) => v === 'true'
const int = (v: string | undefined, def = 0) => {
  const n = Number.parseInt(v ?? '', 10)
  return Number.isFinite(n) ? n : def
}

/** a literal in a format code: characters that mean nothing in a code stay as they are, the rest is quoted */
export function literal(s: string, date = false): string {
  if (!s) return ''
  const safe = date ? /^[ \-/:(),]+$/ : /^[ \-():]+$/
  if (safe.test(s)) return s
  return s
    .split('"')
    .map((p) => (p ? `"${p}"` : ''))
    .join('\\"')
}

/** "#,##0" style integer digits: `min` zeros, grouped by thousands when asked */
function intDigits(min: number, grouping: boolean): string {
  if (!grouping) return min > 0 ? '0'.repeat(Math.min(min, 30)) : '#'
  const d = ('#'.repeat(Math.max(0, 4 - min)) + '0'.repeat(Math.min(min, 30))).split('')
  d.splice(d.length - 3, 0, ',')
  return d.join('')
}

/** a number:number element: integer digits, decimals, embedded texts, display factor */
function numberPart(n: ONode, facts: FormatFacts | undefined, plain: boolean): string {
  // (a style that gives neither, or "at least 0" only, has General's decimals)
  const decimals = n.attrs['number:decimal-places'] ?? (places(n).least > 0 ? String(places(n).most) : undefined)
  // so many of the digits, the first ones, are blank where the number has none (`"-"??`, as in the accounting formats)
  const blank = Math.min(int(n.attrs['number:max-blank-integer-digits'] ?? n.attrs['loext:max-blank-integer-digits']), 30)
  const minInt = Math.max(blank, int(n.attrs['number:min-integer-digits'], decimals === undefined ? 1 : 0))
  const grouping = flag(n.attrs['number:grouping'])
  const embedded = children(n, 'number:embedded-text')
  let int_: string
  if (embedded.length) {
    // texts at digit positions (counted leftwards from the decimal separator)
    const at = new Map<number, string>()
    let far = 0
    for (const e of embedded) {
      const p = int(e.attrs['number:position'])
      at.set(p, (at.get(p) ?? '') + textContent(e))
      far = Math.max(far, p)
    }
    const digits = Math.max(minInt, far, 1)
    int_ = ''
    for (let p = digits; p >= 0; p--) {
      if (at.has(p) && p > 0) int_ += literal(at.get(p)!)
      if (p > 0) int_ += p > minInt ? '#' : p > minInt - blank ? '?' : '0'
      if (grouping && p > 1 && (p - 1) % 3 === 0 && !at.size) int_ += ','
    }
    if (at.has(0)) int_ += literal(at.get(0)!)
  } else {
    let left = blank
    int_ = intDigits(minInt, grouping).replace(/0/g, (d) => (left-- > 0 ? '?' : d))
  }
  let code = int_
  if (decimals === undefined) {
    // general decimals: "General" when nothing else is asked
    if (!grouping && minInt <= 1 && !embedded.length) return 'General'
  } else {
    const { most: d, least: min } = places(n)
    // a whole number without the lone point of "0.##": General shows it so, and any other typed later in full
    if (plain && facts?.whole && d > 0 && !min && !grouping && minInt <= 1 && !embedded.length && !(Number(n.attrs['number:display-factor'] ?? 1) > 1) && n.attrs['number:decimal-replacement'] === undefined) return 'General'
    if (n.attrs['number:decimal-replacement'] !== undefined && d > 0 && min === d) code += '.' + '0'.repeat(d)
    else if (d > 0) code += '.' + '0'.repeat(min) + '#'.repeat(d - min)
  }
  const factor = Number(n.attrs['number:display-factor'] ?? 1)
  if (factor > 1) code += ','.repeat(Math.max(0, Math.min(4, Math.round(Math.log10(factor) / 3))))
  return code
}

function scientificPart(n: ONode): string {
  const d = Math.min(int(n.attrs['number:decimal-places']), 30)
  const minInt = Math.max(1, int(n.attrs['number:min-integer-digits'], 1))
  const interval = int(n.attrs['loext:exponent-interval'] ?? n.attrs['number:exponent-interval'], 1)
  const ip = interval > 1 ? '#'.repeat(Math.max(0, interval - minInt)) + '0'.repeat(minInt) : '0'.repeat(minInt)
  const e = Math.max(1, int(n.attrs['number:min-exponent-digits'], 2))
  return ip + (d ? '.' + '0'.repeat(d) : '') + 'E+' + '0'.repeat(Math.min(e, 5))
}

function fractionPart(n: ONode): string {
  const whole = n.attrs['number:min-integer-digits'] !== undefined ? '# ' : ''
  const num = Math.max(1, Math.min(int(n.attrs['number:min-numerator-digits'], 1), 5))
  const fixed = int(n.attrs['number:denominator-value'])
  const den = fixed > 0 ? String(fixed) : '?'.repeat(Math.max(1, Math.min(int(n.attrs['number:min-denominator-digits'], 1), 5)))
  return `${whole}${'?'.repeat(num)}/${den}`
}

/** the elements of a data style that show the value */
const VALUE_PART = new Set([
  'number:number', 'number:scientific-number', 'number:fraction', 'number:text-content', 'number:boolean',
  'number:day', 'number:month', 'number:year', 'number:day-of-week', 'number:hours', 'number:minutes', 'number:seconds', 'number:am-pm',
])

/** the whole date, for one that a quarter or a week cannot be written for */
const WHOLE_DATE = 'yyyy\\-mm\\-dd'

/** whether a style shows nothing but the number, so that General is the same style */
const bare = (el: ONode) => children(el).every((k) => k.name === 'number:number' || k.name === 'style:text-properties' || k.name === 'style:map' || (k.name === 'number:text' && !textContent(k)))

/** the code of one data style (its own elements, not its maps) */
function section(styles: OdfStyles, el: ONode, facts: FormatFacts | undefined): string {
  const kind = el.name.slice('number:'.length)
  const date = kind === 'date-style' || kind === 'time-style'
  // durations: hours (or minutes) above their range
  let elapsed = kind === 'time-style' && el.attrs['number:truncate-on-overflow'] === 'false'
  let code = ''
  let color = ''
  // names of months and days, and AM / PM: in the language of the style
  let named = false
  const { language, country } = localeOf(styles, el)
  // a style of texts only (an empty one too: LibreOffice's `;;;`) shows no number: its section is empty, not General
  const textOnly = children(el).some((k) => k.name === 'number:text') && !children(el).some((k) => VALUE_PART.has(k.name))
  const period = facts?.period
  /** it asks for a quarter or a week that nothing is told of */
  let unknown = false
  for (const k of children(el)) {
    const long = k.attrs['number:style'] === 'long'
    switch (k.name) {
      case 'style:text-properties': {
        const c = (k.attrs['fo:color'] ?? '').replace('#', '').toUpperCase()
        if (COLOR[c]) color = `[${COLOR[c]}]`
        break
      }
      case 'number:number':
        code += numberPart(k, facts, kind === 'number-style' && bare(el))
        break
      case 'number:scientific-number':
        code += scientificPart(k)
        break
      case 'number:fraction':
        code += fractionPart(k)
        break
      case 'number:currency-symbol': {
        let sym = textContent(k).trim()
        if (!sym) {
          // the sign of the currency the cell is in, else of the country's
          const at = k.attrs['number:country'] ?? localeOf(styles, el).country
          const iso = facts?.currency ?? (at ? COUNTRY[at] : undefined)
          sym = iso && /^[A-Z]{3}$/.test(iso) ? (SYMBOL[iso] ?? iso) : ''
        }
        if (sym) code += /[\]\-"]/.test(sym) ? literal(sym) : `[$${sym}]`
        break
      }
      case 'number:text': {
        const t = textContent(k)
        const blank = k.attrs['loext:blank-width-char']
        if (blank && /^\s*$/.test(t)) code += `_${blank[0]}`
        else if (kind === 'percentage-style' && t.includes('%')) code += t.split('%').map((p) => literal(p)).join('%')
        else code += literal(t, date)
        break
      }
      case 'number:text-content':
        code += '@'
        break
      case 'number:fill-character':
      case 'loext:fill-character': {
        const c = textContent(k)[0]
        if (c) code += `*${c}`
        break
      }
      case 'number:day':
        code += long ? 'dd' : 'd'
        break
      case 'number:month':
        named ||= flag(k.attrs['number:textual'])
        code += flag(k.attrs['number:textual']) ? (long ? 'mmmm' : 'mmm') : long ? 'mm' : 'm'
        break
      case 'number:year':
        code += long ? 'yyyy' : 'yy'
        break
      case 'number:day-of-week':
        named = true
        code += long ? 'dddd' : 'ddd'
        break
      case 'number:hours':
        code += elapsed ? (long ? '[hh]' : '[h]') : long ? 'hh' : 'h'
        elapsed = false
        break
      case 'number:minutes':
        code += elapsed ? (long ? '[mm]' : '[m]') : long ? 'mm' : 'm'
        elapsed = false
        break
      case 'number:seconds': {
        const d = Math.min(int(k.attrs['number:decimal-places']), 3)
        code += (elapsed ? (long ? '[ss]' : '[s]') : long ? 'ss' : 's') + (d ? '.' + '0'.repeat(d) : '')
        elapsed = false
        break
      }
      case 'number:am-pm':
        named = true
        code += 'AM/PM'
        break
      case 'number:boolean':
        return '"TRUE";"TRUE";"FALSE"'
      // no code asks for a quarter or a week: it stands there as the text it is for the date of the cell
      case 'number:quarter': {
        const q = period?.quarter
        if (q) code += literal(!long ? `Q${q}` : language === 'de' ? `${q}. Quartal` : `${q}${['st', 'nd', 'rd', 'th'][q - 1]} quarter`, true)
        else unknown = true
        break
      }
      case 'number:week-of-year':
        if (period) code += literal(String(period.week), true)
        else unknown = true
        break
      // (eras have no Excel code either)
    }
  }
  if (date && unknown) return color + WHOLE_DATE
  if (kind === 'percentage-style' && !code.includes('%')) code += '%'
  const lcid = named && language && !(language === 'en' && (!country || country === 'US')) ? lcidOf(language, country) : undefined
  if (lcid) code = `[$-${lcid.toString(16).toUpperCase()}]${code}`
  return color + (code || (textOnly ? '' : 'General'))
}

/** "value()>=0" → [">=", 0] */
function condition(c: string | undefined): [string, number] | undefined {
  const m = /^\s*value\(\)\s*(>=|<=|!=|<>|=|<|>)\s*(-?[\d.]+(?:[eE][+-]?\d+)?)\s*$/.exec(c ?? '')
  if (!m) return undefined
  const n = Number(m[2])
  return Number.isFinite(n) ? [m[1] === '!=' ? '<>' : m[1], n] : undefined
}

/**
 * The Excel format code of a data style, undefined for none (or General). Conditions (style:map) become the
 * sections of the code: "≥0" makes the usual positive;negative pair, others become [condition] sections.
 */
export function excelFormat(styles: OdfStyles, name: string | undefined, facts?: FormatFacts): string | undefined {
  const el = name ? styles.dataStyles.get(name) : undefined
  if (!el) return undefined
  const maps = children(el, 'style:map')
  // a quarter or a week holds for some dates: the code takes two conditions for that, so not beside those of a style
  const told = maps.length && facts?.period ? { ...facts, period: undefined } : facts
  const main = section(styles, el, told)
  if (told?.period && asksPeriod(el)) {
    const { from, to } = told.period
    const code = `[<${from}]${WHOLE_DATE};[<${to}]${main};${WHOLE_DATE}`
    return code.length > 255 ? WHOLE_DATE : code
  }
  // the styles conditions apply are sections themselves (their own conditions are not followed)
  const sub = (n: string | undefined) => {
    const s = n ? styles.dataStyles.get(n) : undefined
    return s ? section(styles, s, told) : 'General'
  }
  // a format with a section for text is a text style: that section itself, those for numbers in its maps, of which the
  // third is for every number the first two do not take (`A;B;C;text`)
  const third = el.name === 'number:text-style' && maps.length === 3 ? sub(maps[2].attrs['style:apply-style-name']) : undefined
  const conditions = maps
    .map((m) => ({ cond: condition(m.attrs['style:condition']), code: sub(m.attrs['style:apply-style-name']) }))
    .filter((m): m is { cond: [string, number]; code: string } => !!m.cond)
    .slice(0, 2)
  // LibreOffice writes the minus sign of a number itself unless the limits are 0 (`[<-100]0.0` shows -300 as -300.0);
  // Excel leaves it to a section that is for negative numbers alone, so it is written there
  if (conditions.some((m) => m.cond[1]))
    for (const m of conditions) {
      const [op, v] = m.cond
      const negative = op === '<' ? v <= 0 : (op === '<=' || op === '=') && v < 0
      if (negative && /[0#?]|General/.test(m.code.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, ''))) m.code = m.code.replace(/^(?:\[[A-Z][a-z]+\])?/, '$&-')
    }
  let code = main
  if (conditions.length === 1) {
    const [op, v] = conditions[0].cond
    // the main style is the one for the numbers no condition takes
    if (op === '>=' && v === 0) code = `${conditions[0].code};${main}`
    else if (op === '>' && v === 0) code = `[>0]${conditions[0].code};${main}`
    else if (op === '<' && v === 0) code = `${main};${conditions[0].code}`
    else code = `[${op}${v}]${conditions[0].code};${main}`
  } else if (conditions.length === 2) {
    const ops = conditions.map((m) => `${m.cond[0]}${m.cond[1]}`)
    const pos = ops.indexOf('>0')
    const neg = ops.indexOf('<0')
    const two = pos >= 0 && neg >= 0 ? `${conditions[pos].code};${conditions[neg].code};` : `[${ops[0]}]${conditions[0].code};[${ops[1]}]${conditions[1].code};`
    code = two + main
    // (too long with all four: without the one for text, a text is shown as it is)
    if (third !== undefined) code = [`${two}${third};${main}`, two + third].find((c) => c.length <= 255) ?? code
  }
  // every section empty: nothing is shown, text included (`;;;`)
  if (/^;*$/.test(code)) code = ';;;'
  // Excel takes codes of up to 255 characters
  return code === 'General' || code.length > 255 ? undefined : code
}

const asksPeriod = (el: ONode) => children(el).some((k) => k.name === 'number:quarter' || k.name === 'number:week-of-year')

const SYMBOL: Record<string, string> = dict({ USD: '$', EUR: '€', GBP: '£', JPY: '¥', CNY: '¥', INR: '₹', KRW: '₩', RUB: '₽', VND: '₫', CHF: 'CHF' })

/** the format of a value with no data style that Excel would otherwise show as a bare number */
export function fallbackFormat(valueType: string, value: number, currency?: string): string | undefined {
  switch (valueType) {
    case 'date':
      return value % 1 ? 'yyyy\\-mm\\-dd hh:mm:ss' : 'yyyy\\-mm\\-dd'
    case 'time':
      return '[hh]:mm:ss'
    case 'percentage':
      return '0.00%'
    case 'currency': {
      const sym = currency && /^[A-Z]{3}$/.test(currency) ? (SYMBOL[currency] ?? currency) : undefined
      return sym ? `[$${sym}]#,##0.00` : '#,##0.00'
    }
  }
  return undefined
}

/** Excel number-format subset: General, fixed/grouped/percent/scientific/fraction, dates & times, sections & colors. */
import { INDEXED } from '../color'
import { dict } from '../dict'
import { foreignDecimal } from '../number-input'

/** Round a nonnegative value's 15 significant decimal digits without returning to binary. */
export function fixedDecimal(v: number, decimals: number): string {
  if (!Number.isFinite(v)) return String(v)
  const [mantissa, exponent] = v.toExponential(14).split('e')
  let coefficient = BigInt(mantissa.replace('.', ''))
  const shift = Number(exponent) - 14 + decimals
  let digits: string
  if (shift >= 0) digits = coefficient.toString() + '0'.repeat(shift)
  else {
    const divisor = 10n ** BigInt(-shift)
    coefficient = (coefficient + divisor / 2n) / divisor
    digits = coefficient.toString()
  }
  digits = digits.padStart(decimals + 1, '0')
  return decimals ? digits.slice(0, -decimals) + '.' + digits.slice(-decimals) : digits
}

/**
 * Index of the format section Excel applies to n: the second for negatives, the third for zero, otherwise the
 * first. When the section is empty (`;;;`, `0;;"z"`) the value shows nothing, which is returned as null.
 */
export function pickSection(n: number, count: number, isEmpty: (i: number) => boolean): number | null {
  const idx = n < 0 && count > 1 ? 1 : n === 0 && count > 2 ? 2 : 0
  return count > 1 && isEmpty(idx) ? null : idx
}

/**
 * The formats a file names by number alone (ECMA-376 18.8.30). Those of the accounting and currency styles are among
 * them (a cell of the Comma or Currency style has 43 or 44), and those a Chinese, Japanese or Korean Excel writes for
 * dates and times: without them such a cell showed its bare number.
 */
export const BUILTIN_FORMATS: Record<number, string> = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00',
  5: '"$"#,##0_);("$"#,##0)', 6: '"$"#,##0_);[Red]("$"#,##0)', 7: '"$"#,##0.00_);("$"#,##0.00)', 8: '"$"#,##0.00_);[Red]("$"#,##0.00)',
  12: '# ?/?', 13: '# ??/??', 14: 'm/d/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'm/d/yyyy h:mm', 37: '#,##0 ;(#,##0)',
  38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 45: 'mm:ss',
  41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)', 42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)', 44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
  46: '[h]:mm:ss', 47: 'mmss.0', 48: '##0.0E+0', 49: '@',
  // The ids of East Asian locales. 23–26: the currency formats again. Dates and times as a Chinese Excel has them
  // (the ones with 上午/下午 on a 24-hour clock: the engine has no token for the two words).
  23: '"$"#,##0_);("$"#,##0)', 24: '"$"#,##0_);[Red]("$"#,##0)', 25: '"$"#,##0.00_);("$"#,##0.00)', 26: '"$"#,##0.00_);[Red]("$"#,##0.00)',
  27: 'yyyy"年"m"月"', 28: 'm"月"d"日"', 29: 'm"月"d"日"', 30: 'm/d/yy', 31: 'yyyy"年"m"月"d"日"', 32: 'h"时"mm"分"', 33: 'h"时"mm"分"ss"秒"',
  34: 'h"时"mm"分"', 35: 'h"时"mm"分"ss"秒"', 36: 'yyyy"年"m"月"', 50: 'yyyy"年"m"月"', 51: 'm"月"d"日"', 52: 'yyyy"年"m"月"', 53: 'm"月"d"日"',
  54: 'm"月"d"日"', 55: 'h"时"mm"分"', 56: 'h"时"mm"分"ss"秒"', 57: 'yyyy"年"m"月"', 58: 'm"月"d"日"',
}

/** a literal of spaces only: a fraction may have them around its `/` */
const isSpace = (t: Tok | undefined) => t?.k === 'lit' && !t.v.trim()

/**
 * `fill`: a `*` and a character stood before the token: repeated, it fills the width the cell has left. No token of its
 * own: what looks at the tokens beside it (a comma that scales, the `/` of a fraction) reads the number as without it.
 */
type Tok = { fill?: string } & (
  | { k: 'lit'; v: string }
  | { k: 'digit'; v: '0' | '#' | '?' }
  | { k: 'dot' }
  | { k: 'comma' }
  | { k: 'pct' }
  | { k: 'exp'; sign: boolean }
  | { k: 'slash' }
  /** `at`: where the code of a field stands in its section, for those written with `y m d h s` */
  | { k: 'date'; v: string; at?: number }
  | { k: 'text' }
  /** the word `General` inside a longer section: the number in the General format, at that place */
  | { k: 'general' }
  | { k: 'elapsed'; v: 'h' | 'm' | 's'; n: number }
)

/** before the character of a `fill`, in the text while it is put together (no character of a file: XML does not allow it) */
const FILL = '\uffff'
/** the fill before `t`, as it stands in the text */
const mark = (t: Tok) => (t.fill === undefined ? '' : FILL + t.fill)
const withoutFills = (text: string) => text.replace(/\uffff./gsu, '')

interface Section {
  toks: Tok[]
  color?: string
  isDate: boolean
  cond?: { op: string; v: number }
  /** language of `[$-LCID]` */
  lcid?: number
  /** `[DBNum1]`: numbers in East Asian numerals */
  dbnum?: boolean
  hasDigits: boolean
  /** it has a text in quotes, be it an empty one: `""` alone shows nothing */
  quoted?: boolean
}

const COLORS: Record<string, string> = dict({
  black: '#000000', red: '#ff0000', green: '#00a000', blue: '#0000ff', yellow: '#c0c000', magenta: '#ff00ff',
  cyan: '#00c0c0', white: '#ffffff',
})

/** `[Color1]` to `[Color8]` are these names, in this order; 9 to 56 go on in the legacy palette (`[Color10]`: dark green). */
const NUMBERED = ['black', 'white', 'red', 'green', 'blue', 'yellow', 'magenta', 'cyan']
const numberedColor = (n: number): string | undefined => (n >= 1 && n <= 8 ? COLORS[NUMBERED[n - 1]] : n >= 9 && n <= 56 ? INDEXED[n + 7] : undefined)

const JAPANESE = 0x11
/** the eras of the `g` codes by their first day (year, month from 0, day), the newest first: as `g`, `gg` and `ggg` write them */
const ERAS: [string[], number, number, number][] = [
  [['R', '令', '令和'], 2019, 4, 1], [['H', '平', '平成'], 1989, 0, 8], [['S', '昭', '昭和'], 1926, 11, 25], [['T', '大', '大正'], 1912, 6, 30], [['M', '明', '明治'], 1868, 0, 1],
]
const eraOf = (Y: number, M: number, D: number) => ERAS.find(([, y, m, d]) => Y > y || (Y === y && (M > m || (M === m && D >= d))))!

const CHINESE = 0x04
const KOREAN = 0x12
/** whether the LCID is of a Chinese written in traditional characters (Taiwan, Hong Kong, Macau) */
const traditional = (lcid: number | undefined) => lcid !== undefined && [0x0404, 0x0c04, 0x1404, 0x7c04].includes(lcid & 0xffff)

/**
 * `n` (a whole number of up to 16 digits, or one with decimals) as `[DBNum1]` writes it: 一百二十三, in Japanese 百二十三.
 * `field`: a part of a date, where ten is 十 and not 一十. Undefined: it is not read out.
 */
function numerals(n: number, lcid: number | undefined, field = false): string | undefined {
  const [whole, decimals] = String(n).split('.')
  if (!/^\d{1,16}$/.test(whole) || (decimals !== undefined && !/^\d+$/.test(decimals))) return undefined
  const japanese = lcid !== undefined && (lcid & 0x3ff) === JAPANESE
  const digit = '〇一二三四五六七八九'
  const big = traditional(lcid) ? ['', '萬', '億', '兆'] : japanese ? ['', '万', '億', '兆'] : ['', '万', '亿', '兆']
  let out = ''
  /** zeros passed since the last digit written: one 〇 stands for them in Chinese */
  let gap = false
  for (let i = 0; i < whole.length; i++) {
    const at = whole.length - 1 - i
    const d = Number(whole[i])
    const unit = ['', '十', '百', '千'][at % 4]
    if (d === 0) gap = out !== ''
    else {
      if (gap && !japanese) out += digit[0]
      gap = false
      // (Japanese says no "one" before ten, a hundred and a thousand; neither does Chinese for the ten of a date)
      out += (d === 1 && unit && (japanese || (field && !out && unit === '十')) ? '' : digit[d]) + unit
    }
    // the name of the group of four, where the group holds something
    if (at && at % 4 === 0 && Number(whole.slice(Math.max(0, i - 3), i + 1))) {
      out += big[at / 4]
      gap = false
    }
  }
  out ||= digit[0]
  return decimals === undefined ? out : `${out}.${[...decimals].map((d) => digit[Number(d)]).join('')}`
}

interface Names {
  months: string[]
  monthsShort: string[]
  days: string[]
  daysShort: string[]
}

const words = (s: string) => s.split(',')

const EN: Names = {
  months: words('January,February,March,April,May,June,July,August,September,October,November,December'),
  monthsShort: words('Jan,Feb,Mar,Apr,May,Jun,Jul,Aug,Sep,Oct,Nov,Dec'),
  days: words('Sunday,Monday,Tuesday,Wednesday,Thursday,Friday,Saturday'),
  daysShort: words('Sun,Mon,Tue,Wed,Thu,Fri,Sat'),
}

/** names of the languages a `[$-LCID]` code can ask for, by primary language id (the low 10 bits of the LCID) */
const LOCALES: Record<number, Names> = {
  0x2a: {
    months: words('Tháng Một,Tháng Hai,Tháng Ba,Tháng Tư,Tháng Năm,Tháng Sáu,Tháng Bảy,Tháng Tám,Tháng Chín,Tháng Mười,Tháng Mười Một,Tháng Mười Hai'),
    monthsShort: words('Thg1,Thg2,Thg3,Thg4,Thg5,Thg6,Thg7,Thg8,Thg9,Thg10,Thg11,Thg12'),
    days: words('Chủ Nhật,Thứ Hai,Thứ Ba,Thứ Tư,Thứ Năm,Thứ Sáu,Thứ Bảy'),
    daysShort: words('CN,Th 2,Th 3,Th 4,Th 5,Th 6,Th 7'),
  },
  0x0c: {
    months: words('janvier,février,mars,avril,mai,juin,juillet,août,septembre,octobre,novembre,décembre'),
    monthsShort: words('janv.,févr.,mars,avr.,mai,juin,juil.,août,sept.,oct.,nov.,déc.'),
    days: words('dimanche,lundi,mardi,mercredi,jeudi,vendredi,samedi'),
    daysShort: words('dim.,lun.,mar.,mer.,jeu.,ven.,sam.'),
  },
  0x07: {
    months: words('Januar,Februar,März,April,Mai,Juni,Juli,August,September,Oktober,November,Dezember'),
    monthsShort: words('Jan,Feb,Mrz,Apr,Mai,Jun,Jul,Aug,Sep,Okt,Nov,Dez'),
    days: words('Sonntag,Montag,Dienstag,Mittwoch,Donnerstag,Freitag,Samstag'),
    daysShort: words('So,Mo,Di,Mi,Do,Fr,Sa'),
  },
  0x0a: {
    months: words('enero,febrero,marzo,abril,mayo,junio,julio,agosto,septiembre,octubre,noviembre,diciembre'),
    monthsShort: words('ene,feb,mar,abr,may,jun,jul,ago,sep,oct,nov,dic'),
    days: words('domingo,lunes,martes,miércoles,jueves,viernes,sábado'),
    daysShort: words('dom,lun,mar,mié,jue,vie,sáb'),
  },
}

const cjk = (month: string, days: string, daysShort: string): Names => {
  const months = words('1,2,3,4,5,6,7,8,9,10,11,12').map((m) => m + month)
  return { months, monthsShort: months, days: words(days), daysShort: words(daysShort) }
}
const CJK: Record<number, Names> = {
  [JAPANESE]: cjk('月', '日曜日,月曜日,火曜日,水曜日,木曜日,金曜日,土曜日', '日,月,火,水,木,金,土'),
  [CHINESE]: cjk('月', '星期日,星期一,星期二,星期三,星期四,星期五,星期六', '周日,周一,周二,周三,周四,周五,周六'),
  [KOREAN]: cjk('월', '일요일,월요일,화요일,수요일,목요일,금요일,토요일', '일,월,화,수,목,금,토'),
}
const TRADITIONAL = cjk('月', '星期日,星期一,星期二,星期三,星期四,星期五,星期六', '週日,週一,週二,週三,週四,週五,週六')

const namesOf = (lcid: number | undefined): Names => (lcid === undefined ? EN : traditional(lcid) ? TRADITIONAL : (CJK[lcid & 0x3ff] ?? LOCALES[lcid & 0x3ff] ?? EN))

function splitSections(fmt: string): string[] {
  const out: string[] = []
  let cur = ''
  let q = false
  let br = false
  for (let i = 0; i < fmt.length; i++) {
    const c = fmt[i]
    if (c === '\\' && !q) {
      cur += c + (fmt[i + 1] ?? '')
      i++
      continue
    }
    if (c === '"') q = !q
    else if (!q && c === '[') br = true
    else if (!q && c === ']') br = false
    if (c === ';' && !q && !br) {
      out.push(cur)
      cur = ''
    } else cur += c
  }
  out.push(cur)
  return out
}

function parseSection(src: string): Section {
  const toks: Tok[] = []
  let color: string | undefined
  let cond: Section['cond']
  let lcid: number | undefined
  let dbnum = false
  let isDate = false
  let quoted = false
  let i = 0
  /** a fill read, and the place of the token it stands before (of several, the first counts) */
  let fill: { v: string; at: number } | undefined
  const filled = () => {
    if (!fill || toks.length <= fill.at) return
    toks[fill.at].fill = fill.v
    fill = undefined
  }
  const lit = (v: string) => {
    const last = toks[toks.length - 1]
    if (last?.k === 'lit' && !fill) last.v += v
    else toks.push({ k: 'lit', v })
  }
  const lower = src.toLowerCase()
  const japanese = () => lcid !== undefined && (lcid & 0x3ff) === JAPANESE
  /** East Asian codes taken for date fields, with what each stands for in a section that turns out to hold a number */
  const eastAsianAt: { at: number; v: string }[] = []
  while (i < src.length) {
    filled()
    const c = src[i]
    const lc = lower[i]
    if (c === '"') {
      const e = src.indexOf('"', i + 1)
      lit(src.slice(i + 1, e < 0 ? undefined : e))
      quoted = true
      i = e < 0 ? src.length : e + 1
    } else if (c === '\\') {
      lit(src[i + 1] ?? '')
      i += 2
    } else if (c === '_') {
      lit(' ')
      i += 2
    } else if (c === '*') {
      // (a `*` with nothing after it fills nothing)
      const ch = src.codePointAt(i + 1)
      const v = ch === undefined ? '' : String.fromCodePoint(ch)
      if (v) fill ??= { v, at: toks.length }
      i += 1 + v.length
    } else if (c === '[') {
      const e = src.indexOf(']', i)
      const body = src.slice(i + 1, e < 0 ? undefined : e)
      const bl = body.toLowerCase()
      if (COLORS[bl]) color = COLORS[bl]
      else if (bl === 'dbnum1') dbnum = true
      else if (/^color\s*\d+$/.test(bl)) color = numberedColor(Number(bl.slice(5)))
      else if (/^(h+|m+|s+)$/.test(bl)) {
        toks.push({ k: 'elapsed', v: bl[0] as 'h' | 'm' | 's', n: bl.length })
        isDate = true
      } else if (body.startsWith('$')) {
        // [$symbol-LCID]: the symbol shows, the language gives the names of the days and months
        const dash = body.indexOf('-')
        const sym = dash < 0 ? body.slice(1) : body.slice(1, dash)
        if (sym) lit(sym)
        const code = dash < 0 ? '' : body.slice(dash + 1)
        if (/^[0-9a-f]{1,8}$/i.test(code)) lcid = parseInt(code, 16)
      } else {
        const m = /^(<=|>=|<>|<|>|=)\s*(-?[\d.]+)$/.exec(body)
        if (m) cond = { op: m[1], v: Number(m[2]) }
      }
      i = e < 0 ? src.length : e + 1
    } else if (c === '0' || c === '#' || c === '?') {
      toks.push({ k: 'digit', v: c })
      i++
    } else if (c === '.') {
      // ".0" after seconds = fractional seconds; treat as date token
      if (isDate && src[i + 1] === '0') {
        let j = i + 1
        while (src[j] === '0') j++
        toks.push({ k: 'date', v: src.slice(i, j) })
        i = j
      } else {
        toks.push({ k: 'dot' })
        i++
      }
    } else if (c === ',') {
      toks.push({ k: 'comma' })
      i++
    } else if (c === '%') {
      toks.push({ k: 'pct' })
      i++
    } else if ((lc === 'e') && (src[i + 1] === '+' || src[i + 1] === '-')) {
      toks.push({ k: 'exp', sign: src[i + 1] === '+' })
      i += 2
    } else if (c === '/' && toks.some((t) => t.k === 'digit')) {
      toks.push({ k: 'slash' })
      i++
    } else if (c === '@') {
      toks.push({ k: 'text' })
      i++
    } else if (lower.startsWith('general', i)) {
      toks.push({ k: 'general' })
      i += 7
    } else if (lower.startsWith('am/pm', i)) {
      // Excel writes AM and PM however the code is typed. What another locale named by the section writes is not
      // known here: there "am/pm" still shows "pm" (a converted Numbers file asks for it that way).
      toks.push({ k: 'date', v: src[i] === 'a' && lcid !== undefined && lcid !== 0x409 ? 'am/pm' : 'AM/PM' })
      isDate = true
      i += 5
    } else if (lower.startsWith('a/p', i)) {
      toks.push({ k: 'date', v: src[i] === 'a' ? 'a/p' : 'A/P' })
      isDate = true
      i += 3
    } else if (japanese() && (lc === 'g' || lc === 'e')) {
      // the era (`g`, `gg`, `ggg`) and the year in it (`e`, `ee`)
      let j = i
      while (lower[j] === lc) j++
      // (beside a number they are letters, but for the `g` of `ge`, which shows as nothing there too)
      eastAsianAt.push({ at: toks.push({ k: 'date', v: lower.slice(i, j) }) - 1, v: lc === 'g' && lower[j] === 'e' ? '' : src.slice(i, j) })
      i = j
    } else if (lower.startsWith('aaa', i)) {
      // the day of the week, short and whole, in the section's language
      let j = i
      while (lower[j] === 'a') j++
      eastAsianAt.push({ at: toks.push({ k: 'date', v: j - i > 3 ? 'aaaa' : 'aaa' }) - 1, v: src.slice(i, j) })
      i = j
    } else if ('ymdhs'.includes(lc) || (lc === 'g' && lower.startsWith('ge', i)) || lc === 'b') {
      let j = i
      while (lower[j] === lc) j++
      if (lc === 'b' || lc === 'g') lit('')
      else {
        toks.push({ k: 'date', v: lower.slice(i, j), at: i })
        isDate = true
      }
      i = j
    } else {
      lit(c)
      i++
    }
  }
  // (at the end: before nothing)
  if (fill && toks.length <= fill.at) toks.push({ k: 'lit', v: '' })
  filled()
  // a `/` makes a fraction only between a numerator and a denominator; elsewhere (`0 / month`) it is a character
  toks.forEach((t, at) => {
    if (t.k !== 'slash') return
    let a = at - 1
    while (isSpace(toks[a])) a--
    let b = at + 1
    while (isSpace(toks[b])) b++
    const den = toks[b]
    if (toks[a]?.k !== 'digit' || !(den?.k === 'digit' || (den?.k === 'lit' && /^\s*[1-9]/.test(den.v)))) toks[at] = { k: 'lit', v: '/', fill: t.fill }
  })
  const hasDigits = toks.some((t) => t.k === 'digit')
  if (hasDigits) for (const j of eastAsianAt) toks[j.at] = { k: 'lit', v: j.v, fill: toks[j.at].fill }
  else if (eastAsianAt.length) isDate = true
  return { toks, color, isDate, cond, lcid, hasDigits, ...(quoted ? { quoted } : {}), ...(dbnum && !(lcid !== undefined && (lcid & 0x3ff) === KOREAN) ? { dbnum } : {}) }
}

const cache = new Map<string, Section[]>()

function compile(fmt: string): Section[] {
  let s = cache.get(fmt)
  if (!s) {
    // `e` (the year) and `b` (the Buddhist year) are read only as the whole format, which is all that is known of
    // them: elsewhere the letter may be something else (`B2` before a date names the Hijri calendar, `[$-404]e` a
    // year of another count), and stays as it was
    s = fmt === 'e' || fmt === 'b' ? [{ toks: [{ k: 'date', v: fmt }], isDate: true, hasDigits: false }] : splitSections(fmt).map(parseSection)
    if (cache.size > 2000) cache.clear()
    cache.set(fmt, s)
  }
  return s
}

export function isDateFormat(fmt: string): boolean {
  if (!fmt || fmt === 'General') return false
  return compile(fmt)[0].isDate
}

/** how many of the sections of a format are for numbers: in a date's, a last one with `@` is for text (`h:mm;@`, as Excel writes them) */
const forNumbers = (secs: Section[]): number => (secs.length > 1 && secs.length < 4 && secs[0].isDate && secs[secs.length - 1].toks.some((t) => t.k === 'text') ? secs.length - 1 : secs.length)

/**
 * The format a sum of times (`v` days) is shown in, made of the cells' format `fmt`: a time of day runs round after 24
 * hours (31:12 reads 7:12), which is wrong of a duration, so the largest unit the format writes goes on counting: the
 * hours from a day on (`[h]`); where it writes none, the minutes from an hour on (`[mm]`), the seconds from a minute on.
 * A format of a date, one that counts on already and one with AM / PM (a time of the clock: an average of them is one,
 * a sum runs round as it does in a cell) stay as they are. A negative sum has the section for negative numbers.
 */
export function elapsedFormat(fmt: string, v: number): string {
  if (!fmt || fmt === 'General') return fmt
  const secs = compile(fmt)
  const used = v < 0 && forNumbers(secs) > 1 && !secs.some((s) => s.cond) ? 1 : 0
  const { isDate, toks } = secs[used]
  if (!isDate) return fmt
  const fields = toks.flatMap((t) => (t.k === 'date' ? [t] : []))
  if (toks.some((t) => t.k === 'elapsed') || fields.some((t) => !/^[hms.]/.test(t.v))) return fmt
  const of = (unit: string) => fields.find((t) => t.v.startsWith(unit))
  const seconds = of('s')
  // (an `m` with neither hours nor seconds is the month)
  const [code, from] = of('h') ? [of('h'), 1] : seconds && of('m') ? [of('m'), 1 / 24] : [seconds, 1 / 1440]
  if (!code || Math.abs(v) < from) return fmt
  const parts = splitSections(fmt)
  const own = parts[used]
  parts[used] = `${own.slice(0, code.at)}[${own.slice(code.at, code.at! + code.v.length)}]${own.slice(code.at! + code.v.length)}`
  return parts.join(';')
}

/** whether `fmt` shows a number as a percentage: a `%` that is not quoted, nor the width of one (`0_%`) */
export const isPercentFormat = (fmt: string): boolean => fmt.replace(/"[^"]*"|\\.|[_*].|\[[^\]]*\]/g, '').includes('%')

/**
 * The General format: what Excel shows of a number in `max` characters (11 at most, not counting a minus sign): the
 * decimals that fit, rounded, and scientific notation when the integer part does not fit or the number is below
 * 1E-4. `#` when not even that fits.
 */
export function formatGeneral(v: number, max = Infinity, decimal = '.'): string {
  const text = general(v, max)
  return decimal === '.' ? text : text.replace('.', decimal)
}

function general(v: number, max: number): string {
  if (!Number.isFinite(v)) return String(v)
  if (v === 0) return '0'
  const neg = v < 0 ? 1 : 0
  const a = Math.abs(v)
  // room for the digits; the sign only counts against the room it is given
  const room = Math.min(max - neg, 11)
  if (room < 1) return '#'.repeat(Math.max(1, max))
  const e = Number(a.toExponential(14).split('e')[1])
  if (e >= -4 && e < room) {
    const decimals = Math.min(15, room - (e >= 0 ? e + 1 : 1) - 1)
    let s = fixedDecimal(a, Math.max(0, decimals))
    if (s.includes('.')) s = s.replace(/0+$/, '').replace(/\.$/, '')
    // (rounding can add a digit: 99999.9 in 5 characters; or leave nothing: 0.00012 in 3)
    if (s !== '0' && s.split('.')[0].length <= room) return (neg ? '-' : '') + s
  }
  const sci = (digits: number) => {
    const [m, x] = a.toExponential(digits).split('e')
    const exp = Number(x)
    return { mant: m.includes('.') ? m.replace(/0+$/, '').replace(/\.$/, '') : m, exp }
  }
  const expLen = (exp: number) => (Math.abs(exp) >= 100 ? 5 : 4)
  let { mant, exp } = sci(Math.max(0, room - 2 - expLen(e)))
  let digits = room - 2 - expLen(e)
  while (digits > 0 && mant.length + expLen(exp) > room) {
    ;({ mant, exp } = sci(--digits))
  }
  if (mant.length + expLen(exp) > room) return '#'.repeat(Math.max(1, max))
  return (neg ? '-' : '') + mant + 'E' + (exp < 0 ? '-' : '+') + String(Math.abs(exp)).padStart(2, '0')
}

/**
 * The signs numbers are shown with for a reader: what a format code writes as `.` and `,` (the code itself, the file and
 * formulas keep those), and the short date that the built-in formats 14 and 22 stand for. None given: a point, commas
 * and m/d/yyyy. They are plain characters, so that every copy of a room that is given them writes the same.
 */
export interface ShownSigns {
  decimal: string
  group: string
  /** the format code of the reader's short date */
  date?: string
}

const POINT: ShownSigns = { decimal: '.', group: ',' }

/** `x` when it is a `ShownSigns` (it may come from another machine) */
export function signsOf(x: unknown): ShownSigns | undefined {
  const s = x as Partial<ShownSigns> | null | undefined
  const sign = (c: unknown) => typeof c === 'string' && c.length <= 1 && !/\d/.test(c)
  return s && sign(s.decimal) && s.decimal && sign(s.group) && (s.date === undefined || (typeof s.date === 'string' && s.date.length <= 40)) ? (s as ShownSigns) : undefined
}

/** `text` as it is searched and matched where thousands are set apart by a space: the no-break spaces count as the one that is typed (same length) */
export const spaced = (text: string, signs: ShownSigns | undefined): string => (signs?.group === '\u00a0' ? text.replace(/[\u00a0\u202f]/g, ' ') : text)

/**
 * What came of replacing in a number shown with the signs of `s`, as `parseInput` reads it without a locale. Null: it
 * has a separator and is no number written with these signs ("1.5", "0.250" or "1,500 €" where a comma is the decimal
 * sign), so it could be read as another number: it stays the text. By the signs alone, not by a locale's data: every
 * copy of a room replaces alike. `padded`: the cell itself writes 250 as "0.250" (its format is `0,000`).
 */
export function replacedNumber(text: string, s: ShownSigns, padded = false): string | null {
  // (a space is typed for the no-break one between thousands, and either apostrophe for the other)
  const group = s.group === '\u00a0' ? ' ' : s.group
  const t = spaced(text, s).replace(/\u2019/g, "'").trim()
  // (without any of these signs nothing is read in two ways; a formula has its own)
  if (t.startsWith('=') || !(/[.,]/.test(t) || t.includes(s.decimal) || (group && t.includes(group)))) return text
  const lit = (c: string) => c.replace(/[\\^$.*+?()[\]{}|/-]/g, '\\$&')
  const whole = group ? `(?:\\d{1,3}(?:${lit(group)}\\d{3})+|\\d+)` : '\\d+'
  const m = new RegExp(`^([-+]?)(${whole})?(?:${lit(s.decimal)}(\\d*))?((?:[eE][-+]?\\d+)?%?)$`).exec(t)
  return m && (m[2] || m[3]) && (padded || !!m[3] || !foreignDecimal(m[2] ?? '')) ? `${m[1]}${(m[2] ?? '0').replace(/\D/g, '')}${m[3] ? '.' + m[3] : ''}${m[4]}` : null
}

function group(intStr: string, sign: string): string {
  return intStr.replace(/\B(?=(\d{3})+(?!\d))/g, sign)
}

/** Digits to the placeholders they fill from the right: the ones left over show 0, a space (`?`) or nothing (`#`). */
function padPlaces(digits: string, places: { v: string }[]): string {
  let pre = ''
  for (let k = 0; k < places.length - digits.length; k++) pre += places[k].v === '0' ? '0' : places[k].v === '?' ? ' ' : ''
  return pre + digits
}

/** |val| as `mantissa` (with `decs` decimals) and exponent; a step of `intPlaces` digits when there are several (##0.0E+0). */
function scientific(val: number, intPlaces: number, decs: number): { fixed: string; exp: number } {
  if (val === 0) return { fixed: fixedDecimal(0, decs), exp: 0 }
  const [m, e] = val.toExponential(14).split('e')
  const digits = BigInt(m.replace('.', ''))
  const E = Number(e)
  const step = Math.max(1, intPlaces)
  let exp = step > 1 ? Math.floor(E / step) * step : E
  for (;;) {
    // val / 10^exp * 10^decs, from the 15 digits of val
    const shift = E - 14 - exp + decs
    let n: bigint
    if (shift >= 0) n = digits * 10n ** BigInt(shift)
    else {
      const d = 10n ** BigInt(-shift)
      n = (digits + d / 2n) / d
    }
    const s = n.toString().padStart(decs + 1, '0')
    // rounded up to the next power of ten (999.96 as 1000.0): the mantissa starts over a step higher
    if (s.length - decs > step) {
      exp += step
      continue
    }
    return { fixed: decs ? s.slice(0, -decs) + '.' + s.slice(-decs) : s, exp }
  }
}

function formatNumber(v: number, sec: Section, signs: ShownSigns): string {
  const toks = sec.toks
  let val = Math.abs(v)
  const pctCount = toks.filter((t) => t.k === 'pct').length
  val *= Math.pow(100, pctCount)
  const dotIdx = toks.findIndex((t) => t.k === 'dot')
  const expIdx = toks.findIndex((t) => t.k === 'exp')
  const slashIdx = toks.findIndex((t) => t.k === 'slash')
  const firstDigit = toks.findIndex((t) => t.k === 'digit')
  let lastDigit = -1
  toks.forEach((t, i) => t.k === 'digit' && (lastDigit = i))

  // trailing commas after last digit placeholder scale by 1000
  let scale = 0
  for (let i = lastDigit + 1; i < toks.length && toks[i].k === 'comma'; i++) scale++
  val /= Math.pow(1000, scale)
  const grouping = toks.some((t, i) => t.k === 'comma' && i > firstDigit && i < lastDigit)

  if (slashIdx >= 0) return formatFraction(val, sec)

  const intEnd = dotIdx >= 0 ? dotIdx : expIdx >= 0 ? expIdx : lastDigit + 1
  const decToks = dotIdx >= 0 ? toks.slice(dotIdx + 1, expIdx >= 0 ? expIdx : undefined).filter((t) => t.k === 'digit') : []
  const decCount = decToks.length

  // Keep the rounded decimal digits: converting back to a double can add spurious digits
  // at large magnitudes, and toFixed switches to exponential notation at 1e21.
  let exp = 0
  let fixed: string
  if (expIdx >= 0) {
    const sci = scientific(val, toks.slice(0, intEnd).filter((t) => t.k === 'digit').length, decCount)
    fixed = sci.fixed
    exp = sci.exp
  } else fixed = fixedDecimal(val, decCount)
  let [intPart, decPart = ''] = fixed.split('.')
  // decimals: # trims trailing zeros, ? pads with spaces
  if (decCount) {
    const chars = decPart.split('')
    for (let i = decCount - 1; i >= 0; i--) {
      if (chars[i] !== '0') break
      const ph = (decToks[i] as { v: string }).v
      if (ph === '#') chars[i] = ''
      else if (ph === '?') chars[i] = ' '
      else break
    }
    decPart = chars.join('')
  }

  const intToks = toks.slice(0, intEnd)
  const intDigitToks = intToks.filter((t) => t.k === 'digit') as { k: 'digit'; v: string }[]
  const minInt = intDigitToks.filter((t) => t.v === '0').length
  if (intPart === '0' && minInt === 0) intPart = ''
  intPart = padPlaces(intPart, intDigitToks)
  const hasInnerLit = intToks.some((t, i) => t.k === 'lit' && i > firstDigit && i < intEnd)

  let out = ''
  if (!hasInnerLit) {
    let placed = false
    const body = grouping ? group(intPart, signs.group) : intPart
    for (let i = 0; i < intEnd; i++) {
      const t = toks[i]
      out += mark(t)
      if (t.k === 'digit') {
        if (!placed) {
          out += body
          placed = true
        }
      } else if (t.k === 'lit') out += t.v
      else if (t.k === 'pct') out += '%'
    }
    if (!placed) out += body
  } else {
    // right-to-left fill (phone-number style patterns)
    let digits = intPart
    let res = ''
    for (let i = intEnd - 1; i >= 0; i--) {
      const t = toks[i]
      if (t.k === 'digit') {
        if (digits.length) {
          res = digits[digits.length - 1] + res
          digits = digits.slice(0, -1)
        } else if (t.v === '0') res = '0' + res
        else if (t.v === '?') res = ' ' + res
        if (i === firstDigit && digits.length) {
          res = digits + res
          digits = ''
        }
      } else if (t.k === 'lit') res = t.v + res
      else if (t.k === 'pct') res = '%' + res
      res = mark(t) + res
    }
    out = res
  }
  if (dotIdx >= 0) {
    out += mark(toks[dotIdx])
    out += decPart.length || decToks.some((t) => (t as { v: string }).v === '0') ? signs.decimal + decPart : decCount ? signs.decimal : ''
  }
  const tailStart = expIdx >= 0 ? expIdx : dotIdx >= 0 ? dotIdx + 1 : intEnd
  for (let i = tailStart; i < toks.length; i++) {
    const t = toks[i]
    out += mark(t)
    if (t.k === 'exp') {
      const expDigits = toks.slice(i + 1).filter((x) => x.k === 'digit').length || 1
      out += 'E' + (exp < 0 ? '-' : t.sign ? '+' : '') + String(Math.abs(exp)).padStart(expDigits, '0')
      // skip exponent digit tokens
      while (i + 1 < toks.length && toks[i + 1].k === 'digit') out += mark(toks[++i])
    } else if (t.k === 'lit') out += t.v
    else if (t.k === 'pct') out += '%'
  }
  return out
}

/**
 * The fraction Excel shows for x (finite, not negative) with a denominator of at most `maxDen`: the last convergent
 * of its continued fraction that fits, which is not always the nearest fraction there is (.456 as ??/?? is 26/57,
 * though 31/68 is nearer). Computed in doubles, as the SheetJS SSF project does to match what it recorded from
 * Excel: a term the doubles hold a hair under a whole number counts as the number below. So 0.3 gives 2/7 (its third
 * term comes out as 2.9999999999999996) and the .3 of 12.3, a hair over 0.3, gives 1/3.
 */
function convergent(x: number, maxDen: number): [number, number] {
  // under 1/maxDen the only convergent is 0, and no recorded value says Excel shows that: the nearer of 0 and
  // 1/maxDen, as before
  if (x * maxDen < 1) return 1 / maxDen - x < x - 1e-12 ? [1, maxDen] : [0, 1]
  let rest = x
  let [p0, q0, p, q] = [0, 1, 1, 0]
  for (;;) {
    const a = Math.floor(rest)
    const [np, nq] = [a * p + p0, a * q + q0]
    if (nq > maxDen) return [p, q]
    ;[p0, q0, p, q] = [p, q, np, nq]
    if (rest - a < 5e-8) return [p, q]
    rest = 1 / (rest - a)
  }
}

/** Formats |val| as a fraction (`# ?/?`, `?/8`, `# ??/??`); the sign is added by formatValue. */
function formatFraction(val: number, sec: Section): string {
  const toks = sec.toks
  const slash = toks.findIndex((t) => t.k === 'slash')
  type Place = Extract<Tok, { k: 'digit' }>
  const isDigit = (t: Tok): t is Place => t.k === 'digit'
  // numerator: the placeholders before the slash (`ns` to `ne`); whole part: those before them
  let ne = slash
  while (isSpace(toks[ne - 1])) ne--
  let ns = ne
  while (ns > 0 && toks[ns - 1].k === 'digit') ns--
  const numPh = toks.slice(ns, ne).filter(isDigit)
  const wholePh = toks.slice(0, ns).filter(isDigit)
  const hasWhole = wholePh.length > 0
  // denominator: a number written in the format (?/8, ?/16, ?/10), else placeholders
  let ds = slash + 1
  while (isSpace(toks[ds])) ds++
  const after = toks.slice(ds)
  const first = after[0]
  let fixedDen: number | undefined
  let fixedRest = ''
  let denTaken = 0
  let denPh: Place[] = []
  let lead = ''
  if (first?.k === 'lit' && /^\s*[1-9]/.test(first.v)) {
    const m = /^(\s*)(\d+)/.exec(first.v)!
    lead = m[1]
    let digits = m[2]
    fixedRest = first.v.slice(m[0].length)
    denTaken = 1
    // a 0 after it is a placeholder token of the number (?/10); a fill may stand between two digits
    for (let t = after[denTaken]; !fixedRest && t; t = after[++denTaken]) {
      const more = t.k === 'digit' && t.v === '0' ? '0' : t.k === 'lit' && t.fill ? /^\d*/.exec(t.v)![0] : ''
      if (!more) break
      digits += more
      if (t.k === 'lit') fixedRest = t.v.slice(more.length)
    }
    fixedDen = Number(digits)
  } else {
    while (after[denPh.length]?.k === 'digit') denPh.push(after[denPh.length] as Place)
    denTaken = denPh.length
  }
  // (15 places are as far as a number's digits go; many more would be no number at all)
  const maxDen = Math.pow(10, Math.min(denPh.length || 1, 15)) - 1
  let whole = hasWhole ? Math.floor(val) : 0
  const frac = val - whole
  let n = 0
  let d = 1
  if (fixedDen) {
    d = fixedDen
    n = Math.round(frac * d)
  } else [n, d] = convergent(frac, maxDen)
  if (n === d && hasWhole) {
    whole++
    n = 0
  }
  const blank = hasWhole && n === 0
  const wholeText = hasWhole ? padPlaces(whole === 0 && n > 0 ? '' : String(whole), wholePh) : ''
  const numText = padPlaces(String(n), numPh)
  let denText = String(d)
  if (!fixedDen) {
    const zeros = denPh.filter((p) => p.v === '0').length
    denText = denText.padStart(zeros, '0')
    denText += ' '.repeat(Math.max(0, denPh.filter((p) => p.v === '?').length - Math.max(0, denText.length - zeros)))
  }
  let out = ''
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i]
    out += mark(t)
    if (i < ns && t.k === 'digit') {
      if (i === toks.findIndex(isDigit)) out += wholeText
    } else if (i === ns && ns < ne) {
      out += blank ? ' '.repeat(numText.length) : numText
      while (i < ne - 1) out += mark(toks[++i])
    } else if (i === slash) {
      out += blank ? ' ' : '/'
      for (const x of toks.slice(slash + 1, ds)) if (x.k === 'lit') out += mark(x) + x.v
      for (const x of after.slice(0, denTaken)) out += mark(x)
      out += lead + (blank ? ' '.repeat(fixedDen ? String(fixedDen).length : denText.length) : denText)
      i = ds + denTaken - 1
      if (fixedRest) out += fixedRest
    } else if (t.k === 'lit') out += t.v
    else if (t.k === 'pct') out += '%'
  }
  return out
}

export function serialToDate(serial: number, date1904 = false): Date {
  let days = Math.floor(serial)
  const ms = Math.round((serial - days) * 86400000)
  let base: number
  if (date1904) base = Date.UTC(1904, 0, 1)
  else if (days < 60) base = Date.UTC(1899, 11, 31)
  else {
    base = Date.UTC(1899, 11, 30)
    if (days === 60) days = 61
  }
  return new Date(base + days * 86400000 + ms)
}

/** Year, month (0-based), day and weekday (0 = Sunday) of a serial: Excel's calendar, with 1900-01-00, the 29 Feb 1900 and a Sunday for 1/1/1900. */
function civil(n: number, date1904: boolean): { Y: number; M: number; D: number; dow: number } {
  if (date1904) {
    const d = new Date(Date.UTC(1904, 0, 1) + n * 86400000)
    return { Y: d.getUTCFullYear(), M: d.getUTCMonth(), D: d.getUTCDate(), dow: (((n + 5) % 7) + 7) % 7 }
  }
  const dow = (((n - 1) % 7) + 7) % 7
  if (n === 0) return { Y: 1900, M: 0, D: 0, dow }
  if (n === 60) return { Y: 1900, M: 1, D: 29, dow }
  const d = new Date(Date.UTC(1899, 11, 30) + (n < 60 ? n + 1 : n) * 86400000)
  return { Y: d.getUTCFullYear(), M: d.getUTCMonth(), D: d.getUTCDate(), dow }
}

/** whether the `m` at `idx` is the minutes, not the month: it is beside the hours or the seconds */
function isMinute(toks: Tok[], idx: number): boolean {
  for (let j = idx - 1; j >= 0; j--) {
    const t = toks[j]
    if (t.k === 'date') return t.v[0] === 'h'
    if (t.k === 'elapsed') return t.v === 'h'
  }
  for (let j = idx + 1; j < toks.length; j++) {
    const t = toks[j]
    if (t.k === 'date') return t.v[0] === 's'
    if (t.k === 'elapsed') return t.v === 's'
  }
  return false
}

/** one field of a date in a text: how it is written, what it says, and whether digits beside it could be taken for its own */
interface ShownField {
  kind: 'year' | 'short year' | 'month' | 'day' | 'weekday' | 'hour' | 'minute' | 'second' | 'half'
  source: string
  read: (said: string) => number
  open?: boolean
}

interface ShownDate {
  fields: ShownField[]
  pattern: RegExp
}

const shownDates = new WeakMap<Section, ShownDate | null>()
/** the fields of a date that section `sec` writes and the pattern of such a text; null for one that is not read back */
function shownDate(sec: Section): ShownDate | null {
  let of = shownDates.get(sec)
  if (of === undefined) shownDates.set(sec, (of = readShownDate(sec)))
  return of
}

function readShownDate(sec: Section): ShownDate | null {
  const names = namesOf(sec.lcid)
  const lit = (t: string) => t.replace(/[\\^$.*+?()[\]{}|/]/g, '\\$&').replace(/\s+/g, '\\s+')
  const named = (kind: ShownField['kind'], ...lists: string[][]): ShownField => {
    const at = (said: string) => lists.map((l) => l.findIndex((x) => x.toLowerCase() === said.toLowerCase())).find((i) => i >= 0) ?? -1
    return { kind, source: lists.flat().sort((x, y) => y.length - x.length).map(lit).join('|'), read: at, open: /\d/.test(lists.flat().join('')) }
  }
  const digits = (kind: ShownField['kind'], n: number): ShownField => ({ kind, source: n > 1 ? `\\d{${n}}` : '\\d{1,2}', read: Number, open: n < 2 })
  const fields: ShownField[] = []
  let pattern = ''
  // (12/1 and 1/21 are the same text where nothing is between a day and a month of one digit or two)
  let [open, digit] = [false, false]
  const write = (source: string, first: boolean, last: boolean, opens = false): boolean => {
    if ((open && first) || (opens && digit)) return false
    pattern += source
    if (source) [open, digit] = [opens, last]
    return true
  }
  for (const [i, t] of sec.toks.entries()) {
    const text = t.k === 'lit' ? t.v : t.k === 'comma' ? ',' : t.k === 'dot' ? '.' : undefined
    if (text !== undefined) {
      if (!write(lit(text), /^\d/.test(text), /\d$/.test(text))) return null
      continue
    }
    if (t.k !== 'date') return null
    const [c, n] = [t.v[0], t.v.length]
    let f: ShownField
    if (/^(am\/pm|a\/p)$/i.test(t.v)) f = { kind: 'half', source: n > 3 ? '[ap]m' : '[ap]', read: (said) => (/^p/i.test(said) ? 1 : 0) }
    else if (c === 'y') f = n > 2 ? digits('year', 4) : digits('short year', 2)
    // (a name may be written in full where the format cuts it, not the other way round)
    else if (c === 'm' && n > 2 && n !== 5) f = n === 3 ? named('month', names.monthsShort, names.months) : named('month', names.months)
    else if (c === 'd' && n > 2) f = n === 3 ? named('weekday', names.daysShort, names.days) : named('weekday', names.days)
    else if ('mdhs'.includes(c) && n <= 2) f = digits(c === 'd' ? 'day' : c === 'h' ? 'hour' : c === 's' ? 'second' : isMinute(sec.toks, i) ? 'minute' : 'month', n)
    else return null
    const number = f.source.startsWith('\\d') || !!f.open
    if (!write(`(${f.source})`, number, number, f.open)) return null
    fields.push(f)
  }
  return { fields, pattern: new RegExp(`^\\s*${pattern.trim()}\\s*$`, 'iu') }
}

/**
 * The date `v` with what `text` says of it: `text` is what the format `fmt` writes for `v`, or that with something in it
 * changed. What the format does not write (the time of a day, the year of "9 Dec", the century of "9-Dec-25") stays as
 * `v` has it, and the weekday goes with the day. Read by the format alone, not by a locale's data: every copy of a room
 * reads alike. Undefined: a text the format would not write, with a digit or a letter less than it writes too (it would
 * be another date, and nobody would see it), and any text of a format that counts hours on (`[h]`), names an era or
 * parts a second.
 */
export function readAsShown(text: string, v: number, fmt: string, date1904 = false): number | undefined {
  const sec = compile(fmt)[0]
  if (!sec.isDate || v < 0 || v > 2958465) return undefined
  const shown = shownDate(sec)
  const said = shown?.pattern.exec(text)
  if (!shown || !said) return undefined
  // (rounded to the second, as it is shown)
  let day = Math.floor(v)
  let secs = Math.round((v - day) * 86400)
  if (secs >= 86400) [day, secs] = [day + 1, 0]
  const { Y, M, D } = civil(day, date1904)
  let [y, mo, d, h, mi, s] = [Y, M + 1, D, Math.floor(secs / 3600), Math.floor(secs / 60) % 60, secs % 60]
  let half: number | undefined
  for (const [i, f] of shown.fields.entries()) {
    const n = f.read(said[i + 1])
    if (f.kind === 'year') y = n
    else if (f.kind === 'short year') y = Y - (Y % 100) + n
    else if (f.kind === 'month') mo = f.read === Number ? n : n + 1
    else if (f.kind === 'day') d = n
    else if (f.kind === 'hour') h = n
    else if (f.kind === 'minute') mi = n
    else if (f.kind === 'second') s = n
    else if (f.kind === 'half') half = n
  }
  if (half !== undefined) {
    if (shown.fields.some((f) => f.kind === 'hour') && (h < 1 || h > 12)) return undefined
    h = (h % 12) + half * 12
  }
  if (h > 23 || mi > 59 || s > 59) return undefined
  const now = h * 3600 + mi * 60 + s
  // (a part of the day finer than is shown stays, where the time does)
  const time = now === secs ? (day === Math.floor(v) ? v - day : 0) : now / 86400
  let next = now === secs ? v : day + time
  if (y !== Y || mo !== M + 1 || d !== D) {
    if (y < (date1904 ? 1904 : 1900) || y > 9999 || mo < 1 || mo > 12 || d < 1 || d > new Date(Date.UTC(y, mo, 0)).getUTCDate()) return undefined
    const serial = Date.UTC(y, mo - 1, d) / 86400000 + 25569 - (date1904 ? 1462 : 0)
    // (Excel counts a 29 February 1900: its days before March of that year are not those of the calendar)
    if (!date1904 && serial < 61) return undefined
    next = serial + time
  }
  // What is shown then is to say the same, field by field: not a year written twice of which one was changed, nor
  // another weekday (the one of before goes with its day).
  const [was, then] = [v, next].map((x) => shown.pattern.exec(formatValue(x, fmt, date1904).text))
  const same = (f: ShownField, x: string, z: string | undefined) => z !== undefined && f.read(x) === f.read(z)
  return shown.fields.every((f, i) => same(f, said[i + 1], then?.[i + 1]) || (f.kind === 'weekday' && same(f, said[i + 1], was?.[i + 1]))) ? next : undefined
}

function formatDate(v: number, sec: Section, date1904: boolean, decimal: string): string {
  const toks = sec.toks
  const hasAmPm = toks.some((t) => t.k === 'date' && /^(am\/pm|a\/p)$/i.test(t.v ?? ''))
  // Excel rounds to seconds (also for date-only formats), or the digits of ".0", before
  // splitting into fields, so 23:59:59.6 carries into the next day even with m/d/yyyy.
  const fracDigits = Math.min(3, Math.max(0, ...toks.map((t) => (t.k === 'date' && t.v[0] === '.' ? t.v.length - 1 : 0))))
  const unit = Math.pow(10, fracDigits)
  let day = Math.floor(v)
  let ticks = Math.round((v - day) * 86400 * unit)
  if (ticks >= 86400 * unit) {
    day++
    ticks -= 86400 * unit
  }
  const totalTicks = day * 86400 * unit + ticks
  const { Y, M, D, dow } = civil(day, date1904)
  const names = namesOf(sec.lcid)
  const secOfDay = Math.floor(ticks / unit)
  const H = Math.floor(secOfDay / 3600)
  const Mi = Math.floor((secOfDay % 3600) / 60)
  const S = secOfDay % 60
  const frac = ticks % unit
  // (in numerals a field is a number, with no zero before it; a year is its digits one by one)
  const numeral = (n: number) => (sec.dbnum ? numerals(n, sec.lcid, true)! : String(n))
  const pad = (n: number, w = 2) => (sec.dbnum ? numeral(n) : String(n).padStart(w, '0'))
  const year = (y: number) => (sec.dbnum ? [...String(y)].map((d) => numerals(Number(d), sec.lcid)).join('') : String(y))
  let out = ''
  toks.forEach((t, idx) => {
    out += mark(t)
    if (t.k === 'lit') return (out += t.v)
    if (t.k === 'general') return (out += formatGeneral(v, Infinity, decimal))
    if (t.k === 'elapsed') {
      const secs = t.v === 'h' ? 3600 : t.v === 'm' ? 60 : 1
      out += pad(Math.floor(totalTicks / (secs * unit)), t.n)
      return
    }
    if (t.k !== 'date') {
      if (t.k === 'digit') out += t.v === '0' ? '0' : ''
      else if (t.k === 'dot') out += '.'
      else if (t.k === 'comma') out += ','
      else if (t.k === 'pct') out += '%'
      else if (t.k === 'slash') out += '/'
      return
    }
    const tv = t.v
    switch (tv === 'aaaa' || tv === 'aaa' ? tv : tv[0] === 'a' ? 'A' : tv[0]) {
      case 'aaaa':
        out += names.days[dow]
        break
      case 'aaa':
        out += names.daysShort[dow]
        break
      case 'g':
        out += eraOf(Y, M, D)[0][Math.min(tv.length, 3) - 1]
        break
      case 'e': {
        // the year of its era where the section names one (by itself `e` is the year)
        const era = toks.some((x) => x.k === 'date' && x.v[0] === 'g')
        const n = era ? Y - eraOf(Y, M, D)[1] + 1 : Y
        out += tv.length > 1 ? pad(n) : era ? numeral(n) : year(n)
        break
      }
      case 'b':
        // the Buddhist year, its last two digits
        out += pad((Y + 543) % 100)
        break
      case 'y':
        out += tv.length > 2 ? year(Y) : sec.dbnum ? year(Y).slice(-2) : pad(Y % 100)
        break
      case 'm':
        if (tv.length <= 2 && isMinute(toks, idx)) out += tv.length === 2 ? pad(Mi) : numeral(Mi)
        else if (tv.length === 1) out += numeral(M + 1)
        else if (tv.length === 2) out += pad(M + 1)
        else if (tv.length === 3) out += names.monthsShort[M]
        // (the narrow name of a month is its first letter; where months are numbered, `12月`, that is all of it)
        else if (tv.length === 5) out += /^\d/.test(names.months[M]) ? names.months[M] : [...names.months[M]][0]
        else out += names.months[M]
        break
      case 'd':
        if (tv.length === 1) out += numeral(D)
        else if (tv.length === 2) out += pad(D)
        else if (tv.length === 3) out += names.daysShort[dow]
        else out += names.days[dow]
        break
      case 'h': {
        let h = H
        if (hasAmPm) h = h % 12 || 12
        out += tv.length >= 2 ? pad(h) : numeral(h)
        break
      }
      case 's':
        out += tv.length >= 2 ? pad(S) : numeral(S)
        break
      case '.':
        out += decimal + pad(Math.floor(frac / Math.pow(10, fracDigits - (tv.length - 1))), tv.length - 1)
        break
      case 'A':
        {
          const m = tv.length > 3 ? (H < 12 ? 'AM' : 'PM') : H < 12 ? 'A' : 'P'
          out += tv[0] === 'a' ? m.toLowerCase() : m
        }
        break
    }
  })
  return out
}

/** [index in the text, character]: what stands before the index is at the left edge of the cell, what follows at the right */
export type Fill = [number, string]

export interface Formatted {
  text: string
  color?: string
  /** where in `text` the format fills the width of the cell (`*`), and with which character */
  fill?: Fill
  /** a date outside the serials Excel has, or below 0 where days are counted from 1900 (TEXT() gives #VALUE!; a cell shows ########) */
  invalid?: boolean
}

/**
 * A number as a cell with the format `fmt` shows it. `forText`: as TEXT() has it, which does not put a minus sign
 * on what shows as zero (-0.004 as 0.00), and tells a date out of range.
 */
export function formatValue(v: number, fmt: string | undefined, date1904 = false, forText = false, signs = POINT): Formatted {
  const f = formatted(v, fmt, date1904, forText, signs)
  const at = f.text.indexOf(FILL)
  if (at < 0) return f
  // (Excel fills at the first one of a section)
  return { ...f, text: withoutFills(f.text), fill: [at, String.fromCodePoint(f.text.codePointAt(at + 1)!)] }
}

/**
 * Whether section `sec` of a format with conditions is for negative numbers alone: by its own condition, or as what is
 * left after `[>=0]`. It writes the sign itself then, as the second section of a plain format does. (Not what is left
 * after two conditions, nor after `[>0]`: Excel puts the minus there.) A number shown by `@` is shown as it is.
 */
function negativeAlone(sec: Section, [first, second]: Section[]): boolean {
  if (sec.toks.some((t) => t.k === 'text')) return false
  const { cond } = sec
  if (cond) return cond.op === '<' ? cond.v <= 0 : (cond.op === '<=' || cond.op === '=') && cond.v < 0
  return sec === second && first.cond?.op === '>=' && first.cond.v === 0
}

/** `formatValue`, the fills still in the text */
function formatted(v: number, fmt: string | undefined, date1904: boolean, forText: boolean, signs: ShownSigns): Formatted {
  const plain = (x: number) => formatGeneral(x, Infinity, signs.decimal)
  if (!fmt || /^\s*general\s*$/i.test(fmt)) return { text: plain(v) }
  const secs = compile(fmt)
  let sec = secs[0]
  let val = v
  const hasCond = secs.some((s) => s.cond)
  if (hasCond) {
    const test = (s: Section) => {
      if (!s.cond) return false
      const { op, v: c } = s.cond
      return op === '<' ? v < c : op === '<=' ? v <= c : op === '>' ? v > c : op === '>=' ? v >= c : op === '=' ? v === c : v !== c
    }
    sec = secs.find(test) ?? secs.find((s) => !s.cond) ?? secs[0]
    if (secs.length > 1 && !sec.toks.length) return { text: '' }
    // (one whose condition does not hold is taken where nothing else is: it is not for this number)
    if (v < 0 && (!sec.cond || test(sec)) && negativeAlone(sec, secs)) val = -v
  } else {
    const idx = pickSection(v, forNumbers(secs), (i) => !secs[i].toks.length)
    if (idx === null) return { text: '' }
    sec = secs[idx]
    if (idx === 1) val = -v
  }
  // Infinity and NaN (a file's 1e999, or a number that its % takes past the largest) have no digits to compute with.
  // Said here for all that follows: no date is made of them, and no fraction or exponent; a plain number section
  // writes their name among its literals.
  const scaled = val * 100 ** sec.toks.filter((t) => t.k === 'pct').length
  const finite = Number.isFinite(scaled)
  if (!finite && sec.toks.some((t) => t.k === 'slash' || t.k === 'exp')) return { text: String(scaled), color: sec.color }
  if (sec.isDate) {
    // (where days are counted from 1904 a time may be negative, and a date: that of the number without its sign, with a
    // minus before it unless the section is the one for negative numbers)
    if (!finite || v > 2958465 || (date1904 ? v <= -2957004 : v < 0)) return { text: '#'.repeat(8), invalid: true }
    const shown = formatDate(Math.abs(v), sec, date1904, signs.decimal)
    return { text: (val < 0 && (!forText || /[1-9]/.test(shown)) ? '-' : '') + shown, color: sec.color }
  }
  const neg = val < 0
  // no minus before what shows as zero: in TEXT(), and in a cell where no condition took the number (-0.25 is 0 in
  // `[>100]0.0;[<-100]0.0;0`)
  const bareZero = forText || (hasCond && !sec.cond)
  const signed = (text: string): Formatted => ({ text: neg && (!bareZero || /[1-9]/.test(withoutFills(text))) ? '-' + text : text, color: sec.color })
  if (sec.toks.some((t) => t.k === 'general')) {
    // the number stands where the word does; the sign goes before the whole, as with digit placeholders
    const x = Math.abs(val) * Math.pow(100, sec.toks.filter((t) => t.k === 'pct').length)
    const n = (sec.dbnum && numerals(Number(formatGeneral(x)), sec.lcid)) || plain(x)
    return signed(sec.toks.map((t) => mark(t) + (t.k === 'lit' ? t.v : t.k === 'general' || t.k === 'text' ? n : t.k === 'pct' ? '%' : t.k === 'dot' ? '.' : t.k === 'comma' ? ',' : t.k === 'slash' ? '/' : '')).join(''))
  }
  if (!sec.hasDigits) {
    // pure literal / text section ("-" for zero, "" to hide it, etc.)
    // (a section of nothing but `@`s shows a number once: `@@`)
    const once = sec.toks.every((t) => t.k === 'text' || (t.k === 'lit' && !t.v))
    const lit = sec.toks.map((t, i) => mark(t) + (t.k === 'lit' ? t.v : t.k === 'pct' ? '%' : t.k === 'text' && !(once && i) ? plain(val) : '')).join('')
    if (sec.quoted || sec.toks.some((t) => t.k === 'text') || lit) return { text: lit, color: sec.color }
    return { text: plain(v), color: sec.color }
  }
  return signed(formatNumber(val, sec, signs))
}

/**
 * A text as a cell with the format `fmt` shows it. A fourth section is the one for text: empty, it hides it (`;;;`),
 * and a literal in it takes its place. With fewer sections, only one holding `@` says anything about text.
 */
export function formatText(s: string, fmt: string | undefined): string {
  if (!fmt) return s
  const secs = compile(fmt)
  const sec = secs.length >= 4 ? secs[3] : secs.find((x) => x.toks.some((t) => t.k === 'text'))
  if (!sec) return s
  const stands = (t: Tok) => t.k === 'text' || t.k === 'general'
  // digits or date codes and no place for the text: not a text section Excel would take, so the text is left as it is
  if (!sec.toks.some(stands) && (sec.hasDigits || sec.isDate)) return s
  return sec.toks.map((t) => (t.k === 'lit' ? t.v : stands(t) ? s : t.k === 'pct' ? '%' : t.k === 'dot' ? '.' : t.k === 'comma' ? ',' : t.k === 'slash' ? '/' : '')).join('')
}

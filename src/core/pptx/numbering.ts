/** The numbers of a slide's auto-numbered lists: counted by the parser, and by the editor while a text is typed. */

function romanize(n: number): string {
  // a start number comes straight from the file (up to 2^31): past what Roman numerals spell, the number itself
  if (!(n > 0 && n <= 3999)) return String(n)
  const map: [number, string][] = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]
  let s = ''
  for (const [v, r] of map) while (n >= v) (s += r), (n -= v)
  return s
}

/** ① to ⑳, and the black ❶ to ❿, ⓫ to ⓴; past them plain digits */
const circled = (n: number, black: boolean) =>
  n >= 1 && n <= 20 ? String.fromCharCode(!black ? 0x2460 + n - 1 : n <= 10 ? 0x2776 + n - 1 : 0x24eb + n - 11) : String(n)

/** the digits of another script, from its zero */
const digits = (zero: number, n: number) => String(n).replace(/\d/g, (d) => String.fromCharCode(zero + Number(d)))

/** 1 to 99 as East Asian lists write them: 一, 十, 十一, 二十一 */
function hanNumber(n: number): string {
  if (!(n > 0 && n <= 99)) return String(n)
  const d = '一二三四五六七八九'
  const tens = Math.floor(n / 10)
  return (tens ? (tens > 1 ? d[tens - 1] : '') + '十' : '') + (n % 10 ? d[(n % 10) - 1] : '')
}

/** a number in plain digits, for where no font has its own (a PDF without one) */
export function plainNumber(text: string): string {
  return text
    .replace(/[\u2776-\u277f\u24eb-\u24f4]/g, (c) => String(c.charCodeAt(0) < 0x2776 ? c.charCodeAt(0) - 0x24eb + 11 : c.charCodeAt(0) - 0x2776 + 1))
    .replace(/[\u0e50-\u0e59]/g, (c) => String(c.charCodeAt(0) - 0x0e50))
    .replace(/[\u0966-\u096f]/g, (c) => String(c.charCodeAt(0) - 0x0966))
    .normalize('NFKC')
}

export function autoNum(type: string, n: number): string {
  const alpha = (k: number) => (k > 0 && k <= 2600 ? String.fromCharCode(97 + ((k - 1) % 26)).repeat(Math.floor((k - 1) / 26) + 1) : String(k))
  let core = String(n)
  if (type.startsWith('alphaLc')) core = alpha(n)
  else if (type.startsWith('alphaUc')) core = alpha(n).toUpperCase()
  else if (type.startsWith('romanLc')) core = romanize(n)
  else if (type.startsWith('romanUc')) core = romanize(n).toUpperCase()
  else if (type === 'circleNumWdBlackPlain') core = circled(n, true)
  else if (type.startsWith('circleNum')) core = circled(n, false)
  else if (type.startsWith('arabicDb')) core = digits(0xff10, n)
  else if (type.startsWith('thaiNum')) core = digits(0x0e50, n)
  else if (type.startsWith('hindiNum')) core = digits(0x0966, n)
  else if (type.startsWith('ea1')) core = hanNumber(n)
  if (type.endsWith('ParenBoth')) return `(${core})`
  if (type.endsWith('ParenR')) return `${core})`
  if (type.endsWith('DbPeriod')) return `${core}．`
  if (type.endsWith('Period')) return `${core}.`
  if (type.endsWith('Minus')) return `- ${core} -`
  return core
}

/**
 * Counts the paragraphs of one text, in order: the call gives the number of an auto-numbered one (`auto`), and nothing
 * for any other. A list goes on while its level keeps the scheme and `startAt`. A paragraph without a number ends the
 * lists at its level and below; `plain` (it has no bullet at all) does so also when it has no `text`. A paragraph with
 * no `text` is not counted; what it is told is the number it gets once it has some.
 */
export function listCounter() {
  const lists: ({ n: number; type: string; startAt: number } | undefined)[] = []
  return ({ lvl, auto, plain, text }: { lvl: number; auto?: { type: string; startAt: number }; plain: boolean; text: boolean }): string | undefined => {
    if (!auto) {
      if (plain || text) for (let d = lvl; d < 9; d++) lists[d] = undefined
      return undefined
    }
    const at = lists[lvl]
    const n = at && at.type === auto.type && at.startAt === auto.startAt ? at.n + 1 : auto.startAt
    if (text) {
      lists[lvl] = { n, type: auto.type, startAt: auto.startAt }
      for (let d = lvl + 1; d < 9; d++) lists[d] = undefined
    }
    return autoNum(auto.type, n)
  }
}

/**
 * The form a delimited text file (CSV, TSV) is written in: its separator, decimal mark, quotes, line breaks and
 * encoding. `FormReader` notes it while a file is read; a download of that sheet is written in it again.
 */
import { detectSeparator, inQuotes, needsQuotes, SEPARATOR_ROWS, sepDirective, SIGNS_SAMPLE } from '../convert'
import { encoderOf } from '../textfile'
import type { CellXtra } from './cellxtra'
import type { ShownSigns } from './numfmt'
import { T_NUM } from './workbook'

export interface TextDialect {
  sep: string
  /** the decimal mark of the numbers */
  decimal: '.' | ','
  /** which fields are in quotes: those that need them, every text, or every field */
  quotes: 'needed' | 'texts' | 'all'
  /** a blank field is written as `""` */
  quotedBlanks?: boolean
  eol: string
  /** the last line ends with no line break */
  open?: boolean
  /** the file says its separator in a first line of its own, Excel's `sep=;` */
  directive?: boolean
  /** as `TextDecoder` names it */
  encoding: string
  bom: boolean
  /** the file had plain ASCII letters only: which encoding it is in, it does not say */
  ascii?: boolean
}

/** the form of a file nobody gave one. The byte order mark: Excel on Windows reads a file without one in the system's code page */
const PLAIN: TextDialect = { sep: ',', decimal: '.', quotes: 'needed', eol: '\r\n', encoding: 'utf-8', bom: true }

/** the form a sheet that was no text file is written in as CSV: semicolons for a reader whose numbers have a decimal comma, as Excel does. Tabs are read with a point only, and written so */
export function plainDialect(format: 'csv' | 'tsv', signs?: ShownSigns): TextDialect {
  if (format === 'tsv') return { ...PLAIN, sep: '\t' }
  return signs?.decimal === ',' ? { ...PLAIN, sep: ';', decimal: ',' } : PLAIN
}

/** a table with this separator. Between semicolons the decimal mark is the comma: so a `;` file is read (`fieldSigns`) */
export const separated = (sep: string): TextDialect => ({ ...PLAIN, sep, ...(sep === ';' ? { decimal: ',' as const } : {}) })

/** What a file shows of its form while its fields are read. */
export class FormReader {
  eol?: string
  open = false
  /** every byte read so far is an ASCII letter */
  ascii = true
  private texts = { quoted: 0, bare: 0 }
  private numbers = { quoted: 0, bare: 0 }
  private blanks = { quoted: 0, bare: 0 }
  /** a text was in quotes that did not need them */
  private wanton = false

  constructor(
    readonly sep: string,
    private readonly encoding: string,
    private readonly bom: boolean,
    /** where a number written with the other mark than the file's says so (`CellXtra.mark`) */
    private readonly xtra: Map<number, CellXtra>,
    /** the decimal mark of the file, as its numbers are read (`fieldSigns`) */
    private readonly decimal: '.' | ',' = '.',
    private readonly directive = false,
  ) {}

  /** for rows that are read from the file again: they say nothing new of its form, only of their own numbers (put in `xtra`) */
  again(xtra: Map<number, CellXtra>): FormReader {
    return new FormReader(this.sep, this.encoding, this.bom, xtra, this.decimal)
  }

  field(kind: 'texts' | 'numbers' | 'blanks', quoted: boolean, text: string): void {
    this[kind][quoted ? 'quoted' : 'bare']++
    if (quoted && kind === 'texts' && !this.wanton && !needsQuotes(text, this.sep)) this.wanton = true
  }

  /**
   * The number of cell `key` in a file with semicolons, where both `12,5` and `12.5` are read as one. `1.234` among
   * decimal commas is read as a number a bit over one, and means another one to whoever wrote it: as `1,234` it would
   * be wrong for both. So a cell with the other mark than the file's keeps it.
   */
  number(key: number, value: number, text: string, format?: string): void {
    const mark = text.includes(',') ? ',' : text.includes('.') ? '.' : undefined
    // (grouped, the mark it has is the other one by its grouping: `1.000` among decimal commas. A whole number without
    // a format is written without a mark.)
    if (mark && mark !== this.decimal && !format?.includes('#') && (format || !Number.isInteger(value))) this.xtra.set(key, { t: T_NUM, v: value, mark })
  }

  /** the form, as far as the file was read */
  dialect(): TextDialect {
    const { texts, numbers, blanks, wanton } = this
    const all = wanton && !texts.bare && !numbers.bare
    return {
      sep: this.sep,
      decimal: this.decimal,
      quotes: all ? 'all' : wanton && !texts.bare ? 'texts' : 'needed',
      ...(blanks.quoted && !blanks.bare ? { quotedBlanks: true } : {}),
      eol: this.eol ?? PLAIN.eol,
      ...(this.open ? { open: true } : {}),
      ...(this.directive ? { directive: true } : {}),
      encoding: this.encoding,
      // (UTF-16 is not told from other text without it)
      bom: this.bom || this.encoding.startsWith('utf-16'),
      ...(this.ascii && !this.bom && this.encoding === 'utf-8' ? { ascii: true } : {}),
    }
  }
}

/** the formats a field of a text file, or an amount typed into one, takes: a sign or a currency, decimals, `%` */
const AMOUNT = /^\+?(?:"?[$€£¥]"?)?(?:#,##0|0)(?:\.0+)?(?:%| ?"?[€₫]"?)?(?:;-(?:#,##0|0)(?:\.0+)?)?$/

/**
 * `format` with the decimals `v` needs, where it has fewer: what is downloaded of a text file loses no digit (`$5`
 * typed over with `$5.50` is not `$6`). Undefined: the format shows all of it, or is none of a text file's.
 */
export function everyDigit(v: number, format: string): string | undefined {
  if (!AMOUNT.test(format)) return undefined
  // (15 digits: all a computed number is sure of)
  const [, decimals = '', exponent = '0'] = /^-?\d+(?:\.(\d+))?(?:e([-+]\d+))?$/.exec(String(Number((format.includes('%') ? v * 100 : v).toPrecision(15)))) ?? []
  const need = Math.min(30, decimals.length - Number(exponent))
  if (need <= (/\.(0+)/.exec(format)?.[1].length ?? 0)) return undefined
  return format.replace(/(#,##0|0)(\.0+)?/g, `$1.${'0'.repeat(need)}`)
}

/**
 * The first lines of a file as it is written: its `sep=` line, where it had one. Else a first line that reads as one (a
 * cell that says `sep=;`) is put in quotes: opened again, it would be taken for it.
 */
export function topLines(lines: string[], form: TextDialect): void {
  if (form.directive) lines.unshift(`sep=${form.sep}`)
  else if (sepDirective(lines[0] ?? '')) lines[0] = inQuotes(lines[0])
}

/**
 * Would the reader choose this separator? Give it the first rows, across pages if necessary.
 * As in parseStream, the limit counts bytes after the BOM. Undefined while more rows are needed.
 */
export function separatorCheck(form: TextDialect) {
  const encode = encoderOf(form.encoding)!
  const sample = new Uint8Array(SIGNS_SAMPLE)
  let used = 0
  let rows = 0
  return (line: string, last: boolean): boolean | undefined => {
    const room = sample.length - used
    const bytes = encode(line.slice(0, room + 1) + (last && form.open ? '' : form.eol))
    if (!bytes) return true // the file will be written and checked again in UTF-8
    sample.set(bytes.subarray(0, room), used)
    used += bytes.length
    if (line) rows++
    if (!last && rows < SEPARATOR_ROWS && used < sample.length) return
    const text = new TextDecoder(form.encoding).decode(sample.subarray(0, used))
    return detectSeparator(text, !last || used > sample.length) === form.sep
  }
}

/** a field as it is written; `text`: it is no number and no boolean */
export function writeField(v: string, text: boolean, form: TextDialect, protect = false): string {
  const other = protect && text && /[\t;,|]/.test(v)
  const quoted = v === '' ? !!form.quotedBlanks : form.quotes === 'all' || (form.quotes === 'texts' && text) || other || needsQuotes(v, form.sep)
  return quoted ? inQuotes(v) : v
}

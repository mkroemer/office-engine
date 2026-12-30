import { hex } from '../../core/html'
import { declaredBy, type Declared } from '../../core/htmlcss'
import { safeHref } from '../../core/url'
import { parseTsv, tsvCell } from '../../core/xlsx/clip'
import type { CellCss, PastedSheetCell } from '../../core/xlsx/types'

/** the attribute of the HTML a copy puts on the clipboard: which copy it is */
const COPY = 'data-office-engine-copy'
/** past this many cells a copy writes no table: it is told by its text */
const HTML_CELLS = 20_000

/** an id no other copy has, of this viewer or another */
export const newCopyId = () => `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`

/** HTML that shows nothing and says which copy is on its way: put on the clipboard while its cells are being read */
export const copyMark = (id: string) => `<span ${COPY}="${id}"></span>`

/** a copied cell besides its words: how it looks and reads, for the programs that take HTML */
export interface CopiedCell {
  css?: CellCss
  numFmt?: string
  /** its value is text: not to be read as a number where it is pasted */
  text?: boolean
  /** [rows, columns] of the copy it is merged over */
  span?: [number, number]
}

const VALIGN: Record<string, string> = { 'flex-start': 'top', center: 'middle', 'flex-end': 'bottom' }

const attr = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

/** the declarations of a copied cell, and the marks Excel reads its number format and its text by */
function dressed(cell: CopiedCell | undefined): { style: string; marks: string } {
  const css = cell?.css ?? {}
  const out = ['white-space:pre-wrap']
  const say = (property: string, value: string | number | undefined) => value !== undefined && value !== '' && out.push(`${property}:${value}`)
  say('font-weight', css.fontWeight)
  say('font-style', css.fontStyle)
  say('text-decoration', css.textDecoration)
  say('font-size', css.fontSize)
  say('color', css.color)
  // (a gradient or a pattern is no colour another program takes)
  if (/^(#|rgb)/.test(String(css.background ?? ''))) say('background', css.background)
  say('text-align', css.textAlign)
  say('vertical-align', VALIGN[css.alignItems as string])
  say('border-top', css.borderTop)
  say('border-right', css.borderRight)
  say('border-bottom', css.borderBottom)
  say('border-left', css.borderLeft)
  if (css.whiteSpace) out.push('word-wrap:break-word')
  // (every sign escaped, as Excel writes a format in its CSS)
  if (cell?.numFmt && cell.numFmt !== 'General') out.push(`mso-number-format:"${cell.numFmt.replace(/[\r\n]+/g, ' ').replace(/[^A-Za-z0-9\u0080-\uffff]/g, '\\$&')}"`)
  return { style: attr(out.join(';')), marks: cell?.text ? ' x:str' : '' }
}

/**
 * The HTML that goes on the clipboard with the text of copied cells: the cells as a table (one cell as plain words),
 * with their formats where `look` tells them ('covered': a place a merged cell lies over), marked with the id of the
 * copy. Null: nothing to write, or too many cells for a table.
 */
export function copyHtml(id: string, text: string, look?: (row: number, col: number) => CopiedCell | 'covered' | undefined): string | null {
  if (!text) return null
  // (counted before the text is read cell by cell: a column of a million cells is not)
  for (let i = 0, n = 1; i < text.length; i++) if ((text[i] === '\t' || text[i] === '\n') && ++n > HTML_CELLS) return null
  const rows = parseTsv(text)
  const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\r\n?|\n/g, '<br style="mso-data-placement:same-cell">')
  if (rows.length === 1 && rows[0].length === 1) {
    const cell = look?.(0, 0)
    const { style, marks } = dressed(cell === 'covered' ? undefined : cell)
    return `<meta charset="utf-8"><span ${COPY}="${id}"${marks} style="${style}">${esc(rows[0][0])}</span>`
  }
  const td = (v: string, r: number, c: number) => {
    const cell = look?.(r, c)
    if (cell === 'covered') return ''
    const { style, marks } = dressed(cell)
    const [down, across] = cell?.span ?? [1, 1]
    return `<td${across > 1 ? ` colspan="${across}"` : ''}${down > 1 ? ` rowspan="${down}"` : ''}${marks} style="${style}">${esc(v)}</td>`
  }
  const body = rows.map((r, i) => `<tr>${r.map((v, c) => td(v, i, c)).join('')}</tr>`).join('')
  return `<meta charset="utf-8"><table ${COPY}="${id}"><tbody>${body}</tbody></table>`
}

/** the copy the HTML of a clipboard is marked with */
export const copyIdOf = (html: string) => new RegExp(`${COPY}="([a-z0-9-]+)"`).exec(html)?.[1]

/** the last copy of this viewer, as far as telling it on the clipboard goes */
export interface CopyOnClipboard {
  id: string
  /** what went to the clipboard as text; null until the cells are read */
  text: string | null
  /** its id went there too, where a paste can count on finding it */
  marked: boolean
}

/**
 * Whether the clipboard still holds this copy. By the id where there is one: another id is another copy. Without one:
 * not, when the copy put it there and the HTML of the clipboard could be looked at (`html` undefined: it could not,
 * only the text was read); else by the text.
 */
export function holdsCopy(copy: CopyOnClipboard, text: string, html: string | undefined): boolean {
  const id = html ? copyIdOf(html) : undefined
  if (id) return id === copy.id
  if (copy.marked && html !== undefined) return false
  const norm = (t: string) => t.replace(/\r\n?/g, '\n').replace(/\n$/, '')
  return copy.text !== null && norm(text) === norm(copy.text)
}

/**
 * Puts the text of a copy and its HTML on the clipboard, outside a copy event. A browser that takes no HTML from a
 * page gets the text alone.
 */
export async function writeCopy(text: string, id: string, look?: Parameters<typeof copyHtml>[2]): Promise<void> {
  const html = copyHtml(id, text, look)
  if (html && typeof ClipboardItem !== 'undefined' && navigator.clipboard.write) {
    try {
      return await navigator.clipboard.write([new ClipboardItem({ 'text/plain': new Blob([text], { type: 'text/plain' }), 'text/html': new Blob([html], { type: 'text/html' }) })])
    } catch {
      // (refused or not supported: the text alone, which says why if that is refused too)
    }
  }
  await navigator.clipboard.writeText(text)
}

/** the text and the HTML of the clipboard, asked for outside a paste event (undefined: the browser gives the text only) */
export async function readClipboard(): Promise<{ text: string; html: string | undefined }> {
  const clipboard = navigator.clipboard
  if (clipboard.read) {
    try {
      const items = await clipboard.read()
      const of = async (type: string) => {
        const item = items.find((x) => x.types.includes(type))
        return item ? (await item.getType(type)).text() : ''
      }
      return { text: await of('text/plain'), html: await of('text/html') }
    } catch (e) {
      if ((e as Error).name === 'NotAllowedError') throw e
    }
  }
  return { text: await clipboard.readText(), html: undefined }
}

/** the elements that stand on lines of their own */
const BLOCKS = new Set(
  'ADDRESS ARTICLE ASIDE BLOCKQUOTE CAPTION CENTER DD DETAILS DIALOG DIV DL DT FIELDSET FIGCAPTION FIGURE FOOTER FORM H1 H2 H3 H4 H5 H6 HEADER HR LEGEND LI MAIN MENU NAV OL P PRE SECTION SUMMARY TABLE TR UL'.split(' '),
)

/** whether the line breaks written in a text count there (`<pre>`, `white-space: pre-wrap`): elsewhere they are spaces */
function keepsBreaks(text: Node): boolean {
  const by = text.parentElement?.closest<HTMLElement>('pre, textarea, [style*="white-space" i]')
  if (!by) return false
  const how = by.style.whiteSpace
  return how ? /^(pre|break-spaces)/.test(how) : by.matches('pre, textarea')
}

/**
 * The lines of text in an element: one for each block in it (a paragraph, an item of a list), more where it has
 * `<br>`. An empty line is one only where something stands on it (`<p><br></p>`, `<p>&nbsp;</p>`), and none at the ends.
 */
function linesIn(el: Element): string[] {
  const lines: string[] = []
  let line = ''
  const end = () => {
    lines.push(line.replace(/[ \t\r\f\u00a0]+/g, ' ').trim())
    line = ''
  }
  // (what is only the white space between two blocks is no line)
  const edge = (n: Node) => {
    if (!BLOCKS.has(n.nodeName)) return
    if (/[^ \t\r\n\f]/.test(line)) end()
    else line = ''
  }
  // (step by step, not by a call for each level: the depth is the page's)
  let n: Node = el
  walk: for (;;) {
    let into: Node | null = null
    if (n.nodeType === 3) {
      const text = n.nodeValue ?? ''
      if (!text.includes('\n')) line += text
      else if (!keepsBreaks(n)) line += text.replace(/\n/g, ' ')
      else
        text.split('\n').forEach((part, i) => {
          if (i) end()
          line += part
        })
    } else if (n.nodeName === 'BR') end()
    else if (n.nodeName !== 'STYLE' && n.nodeName !== 'SCRIPT') {
      if (n !== el) edge(n)
      // (the cells of a table in a cell are words apart)
      if (n !== el && (n.nodeName === 'TD' || n.nodeName === 'TH')) line += ' '
      into = n.firstChild
    }
    if (into) {
      n = into
      continue
    }
    // (its end, and that of all it is the last of)
    while (n !== el) {
      edge(n)
      if (n.nextSibling) {
        n = n.nextSibling
        continue walk
      }
      n = n.parentNode!
    }
    break
  }
  end()
  let [from, to] = [0, lines.length]
  while (from < to && !lines[from]) from++
  while (to > from && !lines[to - 1]) to--
  return lines.slice(from, to)
}

/** the first table of an HTML clipboard as tab separated text (the page's lines when it has none, each a row) */
export function htmlToTsv(html: string): string {
  // an inert document: nothing in it runs or loads
  const doc = new DOMParser().parseFromString(html, 'text/html')
  const table = doc.querySelector('table')
  if (!table) return linesIn(doc.body).map(tsvCell).join('\n')
  const lines: string[] = []
  /** rows below the one being read that a cell above still covers, by column */
  const covered: number[] = []
  for (const tr of Array.from(table.rows)) {
    const vals: string[] = []
    // (a cell over several rows keeps its column in those below: without this the cells after it stood a column left)
    const under = () => {
      while (covered[vals.length] > 0) {
        covered[vals.length]--
        vals.push('')
      }
    }
    for (const td of Array.from(tr.cells)) {
      under()
      const at = vals.length
      const across = Math.min(100, td.colSpan || 1)
      vals.push(tsvCell(linesIn(td).join('\n')))
      for (let i = 1; i < across; i++) vals.push('')
      const down = Math.min(10_000, td.rowSpan || 1)
      if (down > 1) for (let i = 0; i < across; i++) covered[at + i] = down - 1
    }
    under()
    lines.push(vals.join('\t'))
  }
  return lines.join('\n')
}

/** a table of more cells than this is pasted as its text */
const TABLE_CELLS = 100_000

/** the colors other programs name */
const NAMED: Record<string, string> = {
  black: '#000000', white: '#ffffff', red: '#ff0000', green: '#008000', blue: '#0000ff', yellow: '#ffff00', gray: '#808080',
  grey: '#808080', silver: '#c0c0c0', maroon: '#800000', olive: '#808000', navy: '#000080', teal: '#008080', purple: '#800080',
  fuchsia: '#ff00ff', lime: '#00ff00', aqua: '#00ffff', orange: '#ffa500', windowtext: '#000000', window: '#ffffff',
}

/** the color a value names (`background` may say more beside it) */
function colorIn(value: string | undefined): string | undefined {
  for (const [word] of value?.matchAll(/#[0-9a-f]+|rgba?\([^)]*\)|[a-z-]+/gi) ?? []) {
    const c = hex(word) ?? NAMED[word.toLowerCase()]
    if (c) return c
  }
  return undefined
}

/** a CSS string as its text: without its quotes, `\#` and `\0022` as what they stand for */
const unescapeCss = (v: string) =>
  v.replace(/^(["'])([\s\S]*)\1$/, '$2').replace(/\\(?:([0-9a-f]{1,6}) ?|([\s\S]))/gi, (_, code: string | undefined, c: string) => (code ? String.fromCodePoint(Math.min(parseInt(code, 16), 0x10ffff)) : c))

/** what Excel calls its own formats in `mso-number-format` */
const MSO_FORMATS: Record<string, string> = {
  general: 'General', fixed: '0.00', standard: '#,##0.00', percent: '0.00%', scientific: '0.00E+00', 'short date': 'm/d/yyyy',
  'medium date': 'd-mmm-yy', 'long date': 'dddd, mmmm d, yyyy', 'short time': 'h:mm', 'medium time': 'h:mm AM/PM',
  'long time': 'h:mm:ss AM/PM', 'general date': 'm/d/yyyy h:mm',
}

/** an attribute that holds JSON with numbered keys (Google Sheets) */
function json(el: Element, name: string): Record<string, unknown> | undefined {
  try {
    const v: unknown = JSON.parse(el.getAttribute(name) ?? 'null')
    return v && typeof v === 'object' ? (v as Record<string, unknown>) : undefined
  } catch {
    return undefined
  }
}

/** what a cell holds and how it shows, where the clipboard says (Google Sheets, Excel); `css`: its declarations */
function valueOf(td: Element, text: string, css: Map<string, Declared>): Pick<PastedSheetCell, 'v' | 'numFmt'> {
  const out: Pick<PastedSheetCell, 'v' | 'numFmt'> = {}
  const mso = css.get('mso-number-format')?.value
  if (mso) {
    const code = unescapeCss(mso)
    const named = MSO_FORMATS[code.toLowerCase()]
    // (a name of Excel's that is not one of these says nothing a code could: "Currency")
    if (named || !/^[a-z ]+$/i.test(code) || /^[dmyhs]+$/i.test(code)) out.numFmt = named ?? code
  }
  const google = json(td, 'data-sheets-numberformat')
  if (google) out.numFmt = google['1'] === 1 ? '@' : typeof google['2'] === 'string' ? google['2'] : out.numFmt
  if (out.numFmt === 'General') delete out.numFmt
  const value = json(td, 'data-sheets-value')
  if (value?.['1'] === 2 && typeof value['2'] === 'string') out.v = value['2']
  else if (value?.['1'] === 3 && typeof value['3'] === 'number') out.v = value['3']
  else if (value?.['1'] === 4) out.v = !!value['4']
  else if (td.hasAttribute('x:str')) {
    const s = td.getAttribute('x:str')!
    // (an apostrophe in front marks text, as typed)
    out.v = s === '' || s === `'${text}` ? text : s
  } else if (td.hasAttribute('x:num')) {
    const n = Number(td.getAttribute('x:num') || text || NaN)
    if (Number.isFinite(n)) out.v = n
  } else if (td.hasAttribute('x:bool')) out.v = /^true$/i.test(td.getAttribute('x:bool') || text)
  // LibreOffice: `sdval` is the value, `sdnum` "language;language of the code;code"
  const [lang, of, ...rest] = td.getAttribute('sdnum')?.split(';') ?? []
  const code = rest.join(';')
  const sdval = td.getAttribute('sdval')
  if (out.v === undefined && sdval !== null) {
    const n = Number(sdval || NaN)
    if (Number.isFinite(n)) out.v = code === 'BOOLEAN' ? n !== 0 : n
  }
  // (a code of another language than en-US is written in its signs and letters: not one to take as it is)
  if (!out.numFmt && code && code !== 'BOOLEAN' && (code === '@' || (of === '0' ? lang : of) === '1033')) out.numFmt = code
  if (out.numFmt === 'General') delete out.numFmt
  // (Excel's Text cells)
  if (out.numFmt === '@' && out.v === undefined && text !== '') out.v = text
  return out
}

/** a line of a border as `.5pt solid windowtext` says it */
function borderLine(value: string): NonNullable<PastedSheetCell['borders']>['top'] {
  if (/\b(?:none|hidden)\b/i.test(value)) return undefined
  const kind = /\b(solid|dashed|dotted|double)\b/i.exec(value)?.[1].toLowerCase()
  if (!kind) return undefined
  const m = /(\d*\.?\d+)(pt|px)/i.exec(value)
  // (Excel writes thin .5pt, medium 1pt, thick 1.5pt; a browser 1, 2, 3 px)
  const pt = m ? Number(m[1]) * (m[2].toLowerCase() === 'px' ? 0.5 : 1) : 0.5
  if (m && !Number(m[1])) return undefined
  const style = kind === 'solid' ? (pt < 0.9 ? 'thin' : pt < 1.4 ? 'medium' : 'thick') : (kind as 'dashed' | 'dotted' | 'double')
  return [style, colorIn(value.replace(/\b(solid|dashed|dotted|double)\b/i, '')) ?? '#000000']
}

/** the elements from a cell down to where its text is: each the only thing that holds text in the one above */
function wrappers(td: Element): Element[] {
  const out = [td]
  for (let el = td; ; ) {
    let only: Element | undefined
    for (const n of Array.from(el.childNodes)) {
      if (n.nodeType === 3 && !/\S/.test(n.nodeValue ?? '')) continue
      if (n.nodeType === 8 || n.nodeName === 'BR') continue
      if (n.nodeType !== 1 || only) return out
      only = n as Element
    }
    if (!only) return out
    out.push((el = only))
  }
}

/** how a cell looks, as far as it says: what every program shows anyway (black on white, at the bottom) is nothing said */
function lookOf(td: Element, declared: (el: Element) => Map<string, Declared>): Pick<PastedSheetCell, 'look' | 'borders' | 'link'> {
  const look: NonNullable<PastedSheetCell['look']> = {}
  const borders: NonNullable<PastedSheetCell['borders']> = {}
  let link: string | undefined
  const apply = (el: Element, css: Map<string, Declared>) => {
    const said = (prop: string) => css.get(prop)?.value.toLowerCase()
    const tag = el.tagName
    const weight = said('font-weight')
    if (tag === 'B' || tag === 'STRONG' || tag === 'TH') look.b = true
    if (weight) look.b = /^(?:bold|bolder)$/.test(weight) || Number(weight) >= 600
    if (tag === 'I' || tag === 'EM' || said('font-style') === 'italic') look.i = true
    const deco = said('text-decoration') ?? said('text-decoration-line') ?? ''
    if (tag === 'U' || tag === 'INS' || deco.includes('underline')) look.u = true
    if (tag === 'S' || tag === 'STRIKE' || tag === 'DEL' || deco.includes('line-through')) look.strike = true
    const color = colorIn(said('color') ?? (tag === 'FONT' ? (el.getAttribute('color') ?? undefined) : undefined))
    if (color && color !== '#000000') look.color = color
    const fill = colorIn(said('background-color') ?? said('background') ?? el.getAttribute('bgcolor') ?? undefined)
    if (fill && fill !== '#ffffff') look.fill = fill
    const align = said('text-align') ?? el.getAttribute('align')?.toLowerCase() ?? (tag === 'TH' ? 'center' : undefined)
    if (align === 'left' || align === 'center' || align === 'right') look.align = align
    const valign = said('vertical-align') ?? el.getAttribute('valign')?.toLowerCase()
    if (valign === 'top') look.valign = 'top'
    else if (valign === 'middle') look.valign = 'center'
    if (said('white-space') === 'normal' || said('word-wrap') === 'break-word') look.wrap = true
    if (tag === 'A') link ??= safeHref(el.getAttribute('href')?.trim()) || undefined
  }
  // (what the row says holds for its cells)
  if (td.parentElement) apply(td.parentElement, declared(td.parentElement))
  const own = declared(td)
  for (const el of wrappers(td)) apply(el, el === td ? own : declared(el))
  for (const side of ['top', 'bottom', 'left', 'right'] as const) {
    const said = own.get(`border-${side}`)
    // (a rule for every cell of a page draws its grid, not lines of the cells)
    const line = said && !said.byTag ? borderLine(said.value) : undefined
    if (line) borders[side] = line
  }
  link ??= safeHref(td.querySelector('a[href]')?.getAttribute('href')?.trim()) || undefined
  return { ...(Object.keys(look).length ? { look } : {}), ...(Object.keys(borders).length ? { borders } : {}), ...(link ? { link } : {}) }
}

/** whether an element shows words of its own outside the tables in it */
function wordsOutside(body: Element): boolean {
  const walk = body.ownerDocument.createTreeWalker(body, 4 /* text */)
  for (let n = walk.nextNode(); n; n = walk.nextNode()) if (/\S/.test(n.nodeValue ?? '') && !n.parentElement?.closest('table, style, script')) return true
  return false
}

/**
 * The table an HTML clipboard holds, as cells with their values, looks and merges, a line per row. Null: it has none,
 * or more beside it than the table would bring (`text`: the clipboard's text, '' for none), or too large a one.
 * Where the text of the clipboard is laid out as the table is, its words are the cells' text: HTML runs spaces together.
 */
export function readTable(html: string, text: string): (PastedSheetCell | null)[][] | null {
  if (!/<table/i.test(html)) return null
  const doc = new DOMParser().parseFromString(html, 'text/html')
  const table = doc.querySelector('table')
  if (!table || !doc.body) return null
  if (text && (doc.querySelectorAll('table').length !== 1 || wordsOutside(doc.body))) return null
  const declared = declaredBy(Array.from(doc.querySelectorAll('style'), (s) => s.textContent ?? ''))
  const out: (PastedSheetCell | null)[][] = []
  /** the places cells above and to the left cover, by row */
  const covered: Set<number>[] = []
  const trs = Array.from(table.rows)
  let count = 0
  for (let r = 0; r < trs.length; r++) {
    const line = (out[r] = [] as (PastedSheetCell | null)[])
    const skip = () => {
      while (covered[r]?.has(line.length)) line.push(null)
    }
    for (const td of Array.from(trs[r].cells)) {
      skip()
      const across = Math.min(100, td.colSpan || 1)
      const down = Math.min(trs.length - r, td.rowSpan || 1)
      if ((count += across * down) > TABLE_CELLS) return null
      const at = line.length
      const words = linesIn(td).join('\n')
      line.push({ text: words, ...valueOf(td, words, declared(td)), ...lookOf(td, declared), ...(across > 1 || down > 1 ? { span: [down, across] as [number, number] } : {}) })
      for (let k = 1; k < across; k++) line.push(null)
      for (let k = 1; k < down; k++) for (let x = 0; x < across; x++) (covered[r + k] ??= new Set()).add(at + x)
    }
    skip()
  }
  if (!count) return null
  const typed = text ? parseTsv(text) : []
  if (typed.length === out.length && out.every((line, r) => typed[r].length === Math.max(1, line.length))) {
    out.forEach((line, r) => line.forEach((cell, c) => cell && (cell.text = typed[r][c])))
  }
  return out
}

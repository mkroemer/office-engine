/**
 * HTML → paragraphs of formatted runs: clipboard HTML (main thread, parsed by the browser's DOMParser) and HTML files
 * (also in the worker, where a small DOM-free parser reads them).
 */
import { awayWords, cleanAlt, outsidePicture, webAddress } from './docx/away'
import { readOwnPara, type OwnPara } from './docx/own-para'
import type { ImportPara } from './convert'
import type { Inline, RunSet, RunStyle, TexMath } from './docx/types'
import { namedColor } from './color'
import { cssFont } from './fonts'
import { safeHref } from './url'
import { titleMarks } from './markdown/titles'
import { dataPicture } from './htmlimport'
import { namedEntity } from './entities'
import { hiddenBy, NOWHERE, placeOf, rulesFor, type Align, type Place } from './htmlcss'

/** elements inside one another, at most (as in browsers); the code that reads the tree walks it by calling itself */
const MAX_HTML_DEPTH = 512

export interface PastedPara {
  runs: Inline[]
  heading?: number
  list?: 'bullet' | 'number'
  /** nesting of the list item (0: first level), when deeper */
  level?: number
  /** the first item of a numbered list: the number it has (`<ol start>`, else 1) */
  start?: number
  /** of a paste: the list item the paragraph is a further one of (`<li><p>a</p><p>b</p></li>`): it stands under the item's text, and has no number */
  under?: PastedPara
  /** the `<ul>` / `<ol>` the item is one of: the same object for every item of a list, so a numbered one goes on counting after what stands between two of them */
  listId?: object
  /** `rich` only: a table, in place of a paragraph (`runs` is empty) */
  table?: PastedCell[][]
  /** `rich` only: the caption of the table after it */
  caption?: boolean
  /** the table has lines between its cells (a `border` attribute or style) */
  border?: boolean
  /** the widths its columns are given (a paste's: `Read.cells`) */
  cols?: PastedWidth[]
  /** a file read with where its text is (`Read`): the element that made the paragraph, when one did */
  el?: LElement
  /** a file only: where the paragraph stands */
  place?: Place
  /** of a paste: how its lines are aligned, where the page says it */
  align?: Align
  /** a paragraph that is not read from text: a diagram's drawing (see `htmlParas`) */
  atom?: ImportPara
  /** an empty line of the text (`<p><br></p>`), not a block with nothing in it: the look its line has */
  /** the `<br>` of a file that ends the block it stands in, left out of the runs */
  br?: LElement
  blank?: RunSet
  /** a paste: what our own clipboard says of the paragraph (see docx/own-para.ts) */
  own?: OwnPara
}

/** what the save of a file needs of a reading (see plainmerge.ts): the node of the source each run is read from */
export interface Read {
  from?: Map<Inline, LNode>
  /** an element read as a whole, in place of what it holds: its paragraphs, or null to read it as usual */
  special?: (el: LElement) => PastedPara[] | null
  /** set by the reading: what of the page is not shown, and where the table cell being read stands */
  hidden?: (el: HElement) => boolean
  place?: Place
  /** a mail's: whether the message carries a picture of this address (`cid:…`), which then comes out with it as `target` */
  picture?: (src: string) => boolean
  /** a paste's: see `Pictures` */
  outside?: Pictures
  /** a paste's, whose tables are made as tables: a cell has its background itself, not its text, and the columns their widths */
  cells?: boolean
  /** a paste's: how the page aligns the text of the table cell being read */
  align?: Align
}

/** pictures of a paste that are only an address: nothing is fetched */
export interface Pictures {
  /** the document can name a picture by its address (a Markdown file): it is one. Else it is its alternative text, a link to it */
  named: boolean
  /** counts the ones left out: they show something, and have no such text */
  left: number
}

/** the width of a column of a pasted table: in points, or the part of the table; neither: none is given */
export interface PastedWidth {
  pt?: number
  part?: number
}

/** a cell of a pasted table, with the paragraphs it holds */
export interface PastedCell {
  /** a file's: the `<td>` or `<th>` */
  el?: LElement
  colSpan: number
  rowSpan: number
  paras: PastedPara[]
  /** background color, '#rrggbb' (`bgcolor`, `background-color`) */
  fill?: string
}

/** `rich` only: pictures are runs with the data: URL as `target` (size 0 when the HTML gives none) */
const DATA_IMG = /^data:image\/(?:png|jpe?g|gif|webp|bmp|svg\+xml)[;,]/i
export const MAX_IMG = 25_000_000

type StyleKey = 'fontWeight' | 'fontStyle' | 'textDecoration' | 'textDecorationLine' | 'color' | 'backgroundColor' | 'fontSize' | 'fontFamily' | 'verticalAlign' | 'width' | 'height' | 'whiteSpace' | 'whiteSpaceCollapse' | 'textAlign'
type HStyle = Partial<Record<StyleKey, string>>

/** What the conversion reads of a node: a DOM node, or one of the light parser's */
export interface HNode {
  readonly nodeType: number
  readonly textContent: string | null
  readonly childNodes: ArrayLike<HNode>
}
export interface HElement extends HNode {
  readonly tagName: string
  readonly style: HStyle
  getAttribute(name: string): string | null
}

/** `hidden`: inside an element that is not shown (its pictures say nothing). `box`: the background of the box the text is in, which is not the text's (`layout`): given to text too light to read without it. `pre`: of a paste, its white space counts (`<pre>`, `white-space`). `look`: of a paste, how an element looks by its page's style sheet too (`pastedLook`) */
export type Ctx = RunStyle & { href?: string; fontName?: string; box?: string; mk?: string; paste?: boolean; hidden?: boolean; pre?: boolean; look?: (el: HElement) => HStyle }

export const BLOCK = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'LI', 'TR', 'BLOCKQUOTE', 'PRE', 'SECTION', 'ARTICLE', 'HEADER', 'FOOTER', 'UL', 'OL', 'TABLE', 'TBODY', 'THEAD', 'TFOOT', 'CAPTION', 'DL', 'DT', 'DD', 'FIGURE', 'FIGCAPTION', 'FORM', 'FIELDSET', 'DETAILS', 'SUMMARY', 'MAIN', 'NAV', 'ASIDE', 'ADDRESS', 'CENTER', 'HR'])
/** the block elements that are a paragraph even when they hold nothing; any other is one only for the text it holds */
const OWN_PARA = /^(?:P|LI|H[1-6]|PRE|TR|DT|DD)$/
/** of them, those that are a block in a paste or a mail: there each but a list and the rows of a table is a paragraph */
const PASTED_BLOCK = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'LI', 'TR', 'BLOCKQUOTE', 'PRE', 'SECTION', 'ARTICLE', 'HEADER', 'FOOTER', 'UL', 'OL', 'TABLE', 'TBODY', 'THEAD', 'DL', 'DT', 'DD', 'FIGURE'])
const ROWS = /^(?:TABLE|TBODY|THEAD)$/
/** the white space a browser shows as one space: a no-break space is not of it */
export const SPACES = /[ \t\r\n\f]+/g
/** elements that end the paragraph before them and the one in them, and are none themselves (`rich`) */
const PARTS = new Set(['CENTER', 'NAV', 'ASIDE', 'MAIN', 'ADDRESS', 'FORM', 'FIELDSET', 'DETAILS', 'HR', 'BODY', 'HTML'])
/** of a paste and a mail: these too */
const PASTED_PARTS = new Set([...PARTS, 'FIGCAPTION', 'SUMMARY', 'LEGEND', 'CAPTION'])
/**
 * Boxes of a paste: a paragraph only for the text that is directly in them, or for an empty line. One that starts where
 * nothing is written yet goes on with the paragraph there (that of a list item, a heading), as `<p>` does.
 */
const PASTED_BOX = /^(?:DIV|BLOCKQUOTE|SECTION|ARTICLE|HEADER|FOOTER|FIGURE|DL|DT|DD)$/
/** how such an element says that it is part of the sentence it is in */
const INLINE = /^(?:inline|contents)/i
const SKIP = new Set(['SCRIPT', 'STYLE', 'HEAD', 'TITLE', 'META', 'LINK', 'NOSCRIPT', 'TEMPLATE'])
/**
 * A paragraph or `div`, first in a list item, holds the item's own text (`<li><p>`): no paragraph of its own. Not a
 * heading: the item would be a heading and a list item at once, and a web page written from it keeps only the item.
 */
const ITEM_TEXT = /^(?:P|DIV)$/
/** of a file: any other box that is not a paragraph of its own does too */
const ITEM_BOX = /^(?:P|DIV|CENTER|SECTION|ARTICLE|MAIN|NAV|ASIDE|HEADER|FOOTER|ADDRESS|FORM|FIELDSET|DETAILS|SUMMARY|FIGURE|FIGCAPTION)$/

/**
 * Whether the white space in an element of a paste counts. (A table starts anew: so it is in a page of no doctype, as
 * what the clipboard holds is. `pre-line` keeps the line breaks alone, and is read as before: as `normal`.)
 */
function keepsSpace(el: HElement, base: boolean | undefined): boolean | undefined {
  const said = el.style.whiteSpaceCollapse || el.style.whiteSpace || ''
  if (/^(?:pre|pre-wrap|break-spaces|preserve)(?:\s|$)/i.test(said)) return true
  if (/^(?:normal|nowrap|pre-line|initial|collapse|preserve-breaks|preserve-spaces)(?:\s|$)/i.test(said)) return false
  return el.tagName === 'PRE' ? true : el.tagName === 'TABLE' ? false : base
}

/** what stands in the text for a tab in what Word copies: spaces, or the line it is filled with (a table of contents) */
const TAB_FILL = /^[\s\u00a0._\u00b7-]*$/

/** how many tabs an element of Word's stands for (`mso-tab-count:1 dotted`) */
function msoTabs(el: HElement, css: string): number {
  const m = /(?:^|;)\s*mso-tab-count:\s*(\d{1,2})(?!\d)/i.exec(css)
  return m && TAB_FILL.test(textOf(el)) ? Number(m[1]) : 0
}

/** `named`: a name of CSS is a color too (`yellow`: a paste) */
export function hex(color: string | null | undefined, named = false): string | undefined {
  if (!color) return undefined
  const c = color.trim().toLowerCase()
  if (/^#[0-9a-f]{6}$/.test(c)) return c
  if (/^#[0-9a-f]{3}$/.test(c)) return '#' + [...c.slice(1)].map((x) => x + x).join('')
  const m = /^rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)/.exec(c)
  if (m) {
    if (m[4] !== undefined && Number(m[4]) === 0) return undefined
    return '#' + [m[1], m[2], m[3]].map((v) => Number(v).toString(16).padStart(2, '0')).join('')
  }
  return named ? namedColor(c) : undefined
}

/** what a paste's style sheet can say of an element's look */
const LOOK = ['fontWeight', 'fontStyle', 'textDecoration', 'textDecorationLine', 'color', 'backgroundColor', 'fontSize', 'fontFamily', 'verticalAlign', 'textAlign'] as const

/** the color in a `background`, which can say more; one without a color takes away what was there */
function backgroundOf(css: string): string {
  const c = /#[0-9a-f]{3}(?:[0-9a-f]{3})?\b|rgba?\([^()]*\)/i.exec(css)
  return c ? c[0] : (css.replace(/url\([^()]*\)/gi, ' ').split(/\s+/).find((w) => namedColor(w)) ?? 'transparent')
}

/** declarations as an element's look; `background` as the color in it */
function lookOf(st: HStyle): HStyle {
  const out: HStyle = {}
  for (const k of LOOK) if (st[k]) out[k] = st[k]
  const { background } = st as { background?: string }
  if (background && !out.backgroundColor) out.backgroundColor = backgroundOf(background)
  return out
}

/**
 * What an element of a paste looks like by its `style` and by the page's `<style>`, as Excel and Word write it
 * (`.xl65`). Not taken from the style sheet:
 *  - what Word says of its normal text (`MsoNormal`), which it repeats in every paragraph style: that text looks as the
 *    text of the document it is pasted into
 *  - the look of a heading: the document's heading style gives it
 */
function pastedLook(page: HNode): (el: HElement) => HStyle {
  const sheets = styleSheets(page)
  const rules = rulesFor(sheets)
  const read = new Map<string, HStyle>()
  const said = (body: string) => {
    let st = read.get(body)
    if (!st) read.set(body, (st = lookOf(parseStyle(body))))
    return st
  }
  const sheet = (el: { tagName: string; getAttribute(name: string): string | null }): HStyle => Object.assign({}, ...rules!(el).map(said))
  const normal = rules && sheets.some((css) => css.includes('.MsoNormal')) ? sheet({ tagName: 'P', getAttribute: (n) => (n === 'class' ? 'MsoNormal' : null) }) : undefined
  const seen = new WeakMap<HElement, HStyle>()
  return (el) => {
    let out = seen.get(el)
    if (out) return out
    out = rules ? sheet(el) : {}
    if (/^H[1-6]$/.test(el.tagName)) out = out.textAlign ? { textAlign: out.textAlign } : {}
    else if (normal) for (const k of LOOK) if (out[k] === normal[k]) delete out[k]
    Object.assign(out, lookOf(el.style))
    seen.set(el, out)
    return out
  }
}

/** how an element of a paste aligns the text in it: '' as it comes, undefined when it does not say */
function alignIn(el: HElement, look: HStyle): Align | '' | undefined {
  const attr = el.tagName === 'CENTER' ? 'center' : el.tagName === 'TABLE' ? '' : el.getAttribute('align')
  const said = (/^(?:-\w+-)?(?:left|center|right|justify|start|end|initial)$/i.test(look.textAlign ?? '') ? look.textAlign! : (attr ?? '')).toLowerCase().replace(/^-\w+-/, '')
  if (said === 'left' || said === 'center' || said === 'right' || said === 'justify') return said
  if (said === 'middle') return 'center'
  if (said === 'end') return 'right'
  // (a table starts anew, as in a page of no doctype, which what the clipboard holds is)
  return said === 'start' || said === 'initial' || el.tagName === 'TABLE' ? '' : undefined
}

function sizePt(v: string): number | undefined {
  const m = /^([\d.]+)(pt|px|em|rem)?$/.exec(v.trim())
  if (!m) return undefined
  const n = Number(m[1])
  return m[2] === 'px' ? n * 0.75 : m[2] === 'em' || m[2] === 'rem' ? n * 11 : n
}

/** names of CSS that are no font: what the system shows its own text in, and "some font of this kind" */
const SYSTEM_FONT = /^(?:-apple-system|blinkmacsystemfont|system-ui|ui-[a-z-]+)$/i
const FONT_KIND = /^(?:serif|sans-serif|monospace|cursive|fantasy|math|emoji|fangsong)$/i

/**
 * The font of a pasted `font-family`: its first name that is a font. A list with none gives one of the kind it asks for
 * (the text would be in another kind of letters else); undefined when the list is no list (`inherit`, `var(…)`).
 */
function pastedFont(list: string): string | undefined {
  if (/^\s*(?:inherit|initial|unset|revert|revert-layer)\s*$|\bvar\(/i.test(list)) return undefined
  const names = (list.match(/"[^"]*"|'[^']*'|[^,]+/g) ?? []).map((n) => n.replace(/['"]/g, '').trim()).filter(Boolean)
  const font = names.find((n) => !SYSTEM_FONT.test(n) && !FONT_KIND.test(n))
  if (font || !names.length) return font
  const kinds = names.join(' ')
  return /monospace/i.test(kinds) ? 'Courier New' : /(?:^|[ -])serif/i.test(kinds.replace(/sans-serif/gi, '')) ? 'Times New Roman' : 'Arial'
}

export function styleOf(el: HElement, base: Ctx): Ctx {
  const s: Ctx = { ...base }
  // (from the clipboard of a document read from Markdown: see `Run.mk` of markdown/held)
  const mk = base.paste ? el.getAttribute('data-oe-mk') : null
  if (mk && mk.split(' ').every((id) => /^[\da-f]+\.\d+(~[\da-z]+)?$/.test(id) || titleMarks(id).length)) s.mk = mk
  switch (el.tagName) {
    case 'B':
    case 'STRONG':
      s.b = true
      break
    case 'I':
    case 'EM':
      s.i = true
      break
    case 'U':
    case 'INS':
      s.u = 'single'
      break
    case 'S':
    case 'STRIKE':
    case 'DEL':
      s.strike = true
      break
    case 'SUP':
      s.va = 'sup'
      break
    case 'SUB':
      s.va = 'sub'
      break
    case 'A': {
      const href = safeHref(el.getAttribute('href')?.trim())
      if (href) {
        s.href = href
        s.u = 'single'
        s.color = '#0563c1'
      }
      break
    }
    case 'FONT': {
      const c = hex(el.getAttribute('color'), base.paste)
      if (c) s.color = c
      const f = el.getAttribute('face')
      if (f && base.paste) s.fontName = pastedFont(f) ?? s.fontName
      else if (f) s.fontName = f.split(',')[0].replace(/['"]/g, '').trim()
      break
    }
    case 'CODE':
    case 'KBD':
      s.fontName = 'Courier New'
      break
  }
  const st = base.look?.(el) ?? el.style
  if (st.fontWeight) s.b = st.fontWeight === 'bold' || st.fontWeight === 'bolder' || Number(st.fontWeight) >= 600
  if (st.fontStyle) s.i = st.fontStyle === 'italic' || st.fontStyle === 'oblique'
  const deco = `${st.textDecoration ?? ''} ${st.textDecorationLine ?? ''}`
  if (deco.includes('underline')) s.u = 'single'
  if (deco.includes('line-through')) s.strike = true
  if (st.textDecoration === 'none' && el.tagName !== 'A') s.u = undefined
  const c = hex(st.color, base.paste)
  if (c) s.color = c
  const bg = hex(st.backgroundColor, base.paste)
  if (bg && bg !== '#ffffff') s.hl = bg
  if (st.fontSize) {
    const pt = sizePt(st.fontSize)
    if (pt && pt >= 4 && pt <= 200) s.sz = Math.round(pt * 2) / 2
  }
  if (st.fontFamily && base.paste) s.fontName = pastedFont(st.fontFamily) ?? s.fontName
  else if (st.fontFamily) s.fontName = st.fontFamily.split(',')[0].replace(/['"]/g, '').trim()
  if (st.verticalAlign === 'super') s.va = 'sup'
  else if (st.verticalAlign === 'sub') s.va = 'sub'
  if (!s.hidden && hides(el)) s.hidden = true
  if (base.paste) s.pre = keepsSpace(el, base.pre)
  return s
}

/** all that the `style` attribute of an element says, also what `HStyle` has no name for */
const cssOf = (el: HElement) => parseStyle(el.getAttribute('style') ?? '') as Record<string, string | undefined>

/** whether an element of a file is a block: one of `BLOCK`, but not one that says it is part of its sentence */
export const isBlock = (el: LElement): boolean => BLOCK.has(el.tagName) && !(PARTS.has(el.tagName) && INLINE.test(cssOf(el as unknown as HElement).display ?? ''))

const NOTHING = /^(?:0+\.?0*|\.0+)(?:%|[a-z]+)?$/i
/**
 * Whether an element is not shown, with all it holds: as newsletters hide the text a list of messages previews. (Not
 * one with letters of no size: that closes the gaps between pictures; nor `mso-hide`, which is for Outlook alone.)
 */
function hides(el: HElement): boolean {
  if (el.getAttribute('hidden') !== null) return true
  const st = cssOf(el)
  const none = (v: string | undefined) => v !== undefined && NOTHING.test(v)
  const cut = [st.overflow, st.overflowX, st.overflowY].some((v) => /^(?:hidden|clip)\b/i.test(v ?? ''))
  return /^none$/i.test(st.display ?? '') || /^(?:hidden|collapse)$/i.test(st.visibility ?? '') || none(st.opacity) || (cut && [st.maxHeight, st.height, st.maxWidth, st.width].some(none))
}

/** whether a color is too light to read on a white page */
function light(color: string | undefined): boolean {
  const m = color && /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(color)
  if (!m) return false
  const [r, g, b] = [m[1], m[2], m[3]].map((h) => parseInt(h, 16) / 255)
  return 0.2126 * r + 0.7152 * g + 0.0722 * b > 0.75
}

function toRun(text: string, c0: Ctx): Inline {
  // (light text on a box's dark background keeps that background, or it would not be seen)
  const c: Ctx = c0.box && !c0.hl && light(c0.color) && !light(c0.box) ? { ...c0, hl: c0.box } : c0
  const { href, fontName, box: _box, mk, paste: _paste, hidden: _hidden, pre: _pre, look: _look, ...rest } = c
  const s: RunStyle = { ...rest }
  if (fontName) s.font = cssFont(fontName)
  const d: RunSet = {}
  if (c.b !== undefined) d.b = c.b
  if (c.i !== undefined) d.i = c.i
  if (c.u) d.u = c.u
  if (c.strike) d.strike = true
  if (c.color) d.color = c.color
  if (c.sz) d.sz = c.sz
  if (fontName) d.font = fontName
  if (c.hl) d.hl = c.hl
  if (c.va) d.va = c.va
  return { t: 'text', text, s, d: Object.keys(d).length ? d : undefined, href, ...(mk ? { mk } : {}) } as Inline
}

/** an attribute or style that makes a picture a dot or a line: no width, or one pixel */
const thin = (v: string | null | undefined): boolean => /^[01](?:\.\d*)?(?:p[xt])?(?![\w.%])/i.test((v ?? '').trim())

/**
 * What stands for a picture that is not loaded: its alternative text, in brackets, as mail programs show it. '' for one
 * with nothing to say: without that text, one pixel wide or high (it counts who reads, or spaces the layout; the style
 * is what holds, not the attribute), or hidden, by itself or by what it is in (`c`).
 */
function altWords(img: HElement, c: Ctx): string {
  const alt = cleanAlt(img.getAttribute('alt') ?? '').trim()
  return alt && !unseen(img, c) ? `[${alt}]` : ''
}

const unseen = (img: HElement, c: Ctx): boolean =>
  !!c.hidden || hides(img) || thin(img.style.width || img.getAttribute('width')) || thin(img.style.height || img.getAttribute('height'))

/** an emoji a page draws as a picture: its text is the emoji */
const EMOJI = /^(?=.*[\p{Extended_Pictographic}\p{Regional_Indicator}])[\p{Extended_Pictographic}\p{Emoji_Component} ]+$/u

/** what a paste has for a picture that is only an address (`Pictures`); null: nothing. `lost`: one that was shown from that address, said to be left out however small */
function pastedPicture(img: HElement, src: string, c: Ctx, how: Pictures, lost: boolean): Inline | null {
  // (one that is kept from screen readers stands beside what it shows: a formula, drawn)
  if (unseen(img, c) || /^true$/i.test(img.getAttribute('aria-hidden') ?? '')) return null
  const said = img.getAttribute('alt')
  const alt = cleanAlt(said ?? '').trim()
  // (`alt=""` is for a picture that only decorates, and on many a page for any: a small one is not missed)
  const big = [img.getAttribute('width') || img.style.width, img.getAttribute('height') || img.style.height].every((v) => lengthPt(v) >= 48)
  if (!lost && !alt && said !== null && !big) return null
  if (EMOJI.test(alt)) return toRun(alt, c)
  const href = webAddress(src)
  const at = how.named && href ? outsidePicture(src, alt) : null
  if (at) return { t: 'img', target: '', w: 0, h: 0, ...at, ...(c.href ? { href: c.href } : {}) } as Inline
  if (lost || !alt) how.left++
  // (in a link it is what the link says)
  return alt ? toRun(alt, c.href || !href ? c : { ...c, href, u: 'single', color: '#0563c1' }) : null
}

/** the text of a node and what is inside it (the light parser's elements have no textContent) */
function textOf(n: HNode): string {
  return n.nodeType === 3 ? (n.textContent ?? '') : Array.from(n.childNodes).map(textOf).join('')
}

const TEX_ENCODING = /^(?:application\/x-tex|application\/x-latex|text\/x-tex|text\/x-latex|tex|latex)$/i

/** the TeX of a MathML element, from its TeX annotation; null when it has none */
function texAnnotation(n: HNode): string | null {
  for (const k of Array.from(n.childNodes)) {
    if (k.nodeType !== 1) continue
    const e = k as HElement
    if (e.tagName.toUpperCase() === 'ANNOTATION' && TEX_ENCODING.test((e.getAttribute('encoding') ?? '').trim())) return textOf(e)
    const inner = texAnnotation(e)
    if (inner !== null) return inner
  }
  return null
}

/** whether the marker text Word writes in front of a list paragraph ("1.", "a)", "(i)") numbers, as opposed to a bullet ("·", "o", "§") */
const NUMBERED = /^\(?[\dA-Za-z]{1,4}[.)]$/

/** a size in an attribute or style: px or pt (no unit: px), in points */
function lengthPt(v: string | null | undefined): number {
  // (the spaces after the number are read by one part only: by two, every way to share them was tried)
  const m = /^\s*([\d.]+)\s*(?:(px|pt)\s*)?$/i.exec(v ?? '')
  return m ? Math.round(Number(m[1]) * (m[2]?.toLowerCase() === 'pt' ? 1 : 0.75) * 10) / 10 : 0
}

/** the level Word gives a list paragraph (`mso-list: l0 level2 lfo1`), looked for once in each declaration */
function msoLevel(css: string): RegExpExecArray | null {
  for (const decl of css.split(';')) {
    const at = decl.search(/mso-list:/i)
    const m = at < 0 ? null : /level(\d+)/i.exec(decl.slice(at + 'mso-list:'.length))
    if (m) return m
  }
  return null
}

/** whether a style gives its element a border: a `border` that is not none, hidden or of no width ("0", "0px") */
function styledBorder(style: string): boolean {
  // (the last one said is the one that holds)
  const value = [...style.matchAll(/(?:^|;)\s*border\s*:\s*([^;]*)/gi)].at(-1)?.[1].trim()
  if (!value) return false
  return !value.split(/\s+/).some((part) => /^(?:none|hidden|(?:0+(?:\.0*)?|\.0+)[a-z%]*)$/i.test(part))
}

/**
 * Converts HTML (clipboard from Word, Google Docs, web pages; .html files) into paragraphs of formatted runs (`dom`: false reads it with the light parser also where DOMParser exists, as the worker does).
 * `rich` (the clipboard, mail): data: pictures come out as picture runs and, with `tables`, tables as `table` paragraphs; else a table is flattened to tab-separated lines. A picture that does not come out is its alternative text, and a paragraph ends at a `<center>`, a `<form>`… too (`PARTS`). Without it pictures are left out, and those elements are read through. An HTML file is read by `fileParas`: there they are blocks (`isBlock`), which the save cuts its source by too (see plainmerge.ts).
 * `paste`: a paste into the editor, where what our own clipboard says (`data-oe-*`) counts, `pictures` says what a
 * picture that does not come out leaves, and a box around other blocks leaves no empty paragraph; in a file or a mail not.
 * `layout` (a mail message): a table of one column that holds tables lays the page out (a newsletter's): its cells come
 * one after the other, the tables in them as tables; the background of a block (a cell, a box) is not the text's
 * `picture` (a mail message): see `Read`
 */
export function htmlToParas(html: string, dom = true, rich?: { tables: boolean; layout?: boolean; paste?: boolean; picture?: Read['picture']; pictures?: Pictures; cells?: boolean }): PastedPara[] {
  const page = dom && typeof DOMParser !== 'undefined' ? new DOMParser().parseFromString(html, 'text/html') : null
  const body: HNode = page ? page.body : parseHtml(html)
  // (Excel and Word write their style sheet in the head)
  return convert(body, rich?.paste ? { paste: true, look: pastedLook(page?.documentElement ?? body) } : {}, !!rich, !!rich?.tables, !!rich?.layout, { picture: rich?.picture, outside: rich?.pictures, cells: rich?.cells })
}

/**
 * Whether clipboard HTML holds text out of a paragraph, not the paragraph: our own says so (`data-oe-part`), and Word
 * begins what was copied inside the element of the paragraph then, not before it.
 */
export function isPartOfPara(html: string): boolean {
  if (/<[a-z][^<>]*\sdata-oe-part\b/i.test(html)) return true
  const at = html.lastIndexOf('<!--StartFragment')
  return at >= 0 && [...html.slice(0, at).matchAll(/<(\/?)(?:p|li|h[1-6])(?=[\s>])/gi)].at(-1)?.[1] === ''
}

/** the paragraphs of a file, from the tree of the light parser: the one reading of it, for the view and for the save */
export function fileParas(root: LElement, read: Read): PastedPara[] {
  return convert(root, {}, true, true, false, read)
}

/** elements whose background is a box's, not the text's (`layout`) */
const BOXES = new Set([...PASTED_BLOCK, ...PARTS, 'TD', 'TH', 'TFOOT'])

/** the style of an element; with `layout`, the background of a box is left to the box */
function styleIn(el: HElement, base: Ctx, layout: boolean): Ctx {
  const s = styleOf(el, base)
  if (layout && BOXES.has(el.tagName)) {
    // (as `background-color`, or the `bgcolor` newsletters still write)
    const own = s.hl !== base.hl ? s.hl : hex(el.getAttribute('bgcolor'))
    if (own) s.box = own
    s.hl = base.hl
  }
  return s
}

/** whether an element has one of these inside it */
const holds = (el: HElement, tags: Set<string>): boolean => Array.from(el.childNodes).some((k) => k.nodeType === 1 && (tags.has((k as HElement).tagName) || holds(k as HElement, tags)))
const TABLES = new Set(['TABLE'])
const SHOWN = new Set(['TABLE', 'IMG'])

/**
 * A table that lays a page out (`layout`): one that holds tables, and has one column of content (cells left empty for
 * margins apart). Its rows are taller than a page more often than not: they are read as the content they hold.
 */
const laysOut = (table: HElement): boolean =>
  holds(table, TABLES) && tableRows(table).every((tr) => cellsOf(tr).filter((td) => textOf(td).trim() || holds(td, SHOWN)).length <= 1)

function convert(root: HNode, base: Ctx, rich: boolean, tables: boolean, layout = false, read: Read = {}): PastedPara[] {
  const out: PastedPara[] = []
  let cur: PastedPara | null = null
  const file = !!(read.from || read.special)
  const hidden = read.hidden ?? (read.hidden = hiddenBy(styleSheets(root)))
  /** where the block being read stands */
  let place: Place = read.place ?? NOWHERE
  /** of a paste: the list item being read, once its own paragraph is there */
  let host: PastedPara | null = null
  /** of a paste: how the text being read is aligned */
  let align: Align | '' = read.align ?? ''
  const para = (props: Partial<PastedPara> = {}) => {
    cur = { runs: [], ...(file && place !== NOWHERE ? { place } : {}), ...(align ? { align } : {}), ...(host && !props.list && !props.heading ? { under: host } : {}), ...props }
    out.push(cur)
    return cur
  }
  /** an `<ol start>` being read: the number of its first item, at the depth of its items */
  let olStart: { depth: number; n: number } | null = null
  /** the paragraph of the list item opened last */
  let item: PastedPara | null = null
  const waits = (p: PastedPara | null) => (p?.runs.every((r) => r.t === 'text' && r.text === ' ') ? p : null)
  /** `item` while it has nothing in it but the white space of the source */
  const emptyItem = () => waits(item)
  /** the paragraphs boxes of a paste made (`PASTED_BOX`) */
  const boxes = new Set<PastedPara>()
  /** the runs of a paste whose spaces count, at the edges of a paragraph too */
  const kept = new Set<Inline>()
  const block = (n: HNode | undefined) => n?.nodeType === 1 && PASTED_BLOCK.has((n as HElement).tagName)
  const cell = /^T[DH]$/.test((root as HElement).tagName ?? '')
  /** the last `<br>` of a paste, not of a cell in it. `alone`: no paragraph was open. `mark`: the browser's, for "copied up to the end of the paragraph" */
  let lastBr: { br: Inline; alone: boolean; mark: boolean } | null = null
  /** a run of the current paragraph, read from `node` */
  const add = (run: Inline, node: HNode) => {
    ;(cur ?? para()).runs.push(run)
    read.from?.set(run, node as LNode)
  }
  const walk = (node: HNode, c: Ctx, list: 'bullet' | 'number' | undefined, depth: number, pre: boolean, listId?: object) => {
    const nodes = Array.from(node.childNodes)
    // (Word writes the spaces of a row of them as no-break ones, and says that they are not)
    const spaceRun = c.paste && node.nodeType === 1 && /mso-spacerun:\s*yes/i.test((node as HElement).getAttribute?.('style') ?? '')
    for (const [i, child] of nodes.entries()) {
      if (child.nodeType === 3) {
        let text = child.textContent ?? ''
        // (white space beside a block is how the source is laid out, also where white space counts)
        const keep = c.pre && !(/^[ \t\r\n\f]*$/.test(text) && (block(nodes[i - 1]) || block(nodes[i + 1])))
        if (keep) {
          if (!text) continue
          const run = toRun(text.replace(/\r\n?/g, '\n'), c)
          kept.add(run)
          add(run, child)
          continue
        }
        if (spaceRun && /\u00a0/.test(text) && !/\S/.test(text)) {
          const run = toRun(' '.repeat(text.replace(SPACES, ' ').length), c)
          kept.add(run)
          add(run, child)
          continue
        }
        // (white space between two elements is no paragraph of its own; a no-break space is not white space)
        if (!pre && !cur && (read.from || read.special ? /^[ \t\r\n\f]*$/.test(text) : !text.trim())) continue
        if (pre) text = text.replace(/\r\n?/g, '\n')
        // a file, a mail (`layout`) and a paste keep their no-break spaces; elsewhere only one that stands alone stays one
        else if (read.from || read.special || layout || c.paste) text = text.replace(SPACES, ' ')
        else text = text.replace(/[\s\u00a0]+/g, (m) => (m === '\u00a0' ? m : ' '))
        if (!text) continue
        add(toRun(text, c), child)
        continue
      }
      if (child.nodeType !== 1) continue
      const el = child as HElement
      // (what a browser does not show is left out of a file's view; a save keeps it. A paste and a mail show it)
      if (SKIP.has(el.tagName) || (file && hidden(el))) continue
      const whole = read.special?.(el as LElement)
      if (whole) {
        out.push(...whole)
        cur = null
        continue
      }
      const css = el.getAttribute('style') ?? ''
      // Word writes the list marker as text of its own, in an element it marks to be ignored: the paragraph is the item
      if (/mso-list:\s*ignore/i.test(css)) {
        if (cur) markers.set(cur, textOf(el).replace(/\s+/g, ''))
        continue
      }
      const tabs = c.paste ? msoTabs(el, css) : 0
      if (tabs) {
        add(toRun('\t'.repeat(tabs), styleOf(el, c)), el)
        continue
      }
      if (el.tagName === 'BR') {
        const alone = !cur
        const br = toRun('\n', c)
        add(br, el)
        if (c.paste && !cell) lastBr = { br, alone, mark: /\bApple-interchange-newline\b/.test(el.getAttribute('class') ?? '') }
        continue
      }
      // MathML that says its TeX (a Markdown formula, ours copied, KaTeX / Wikipedia): the formula; other MathML: its text
      if (el.tagName.toUpperCase() === 'MATH') {
        const tex = texAnnotation(el)
        if (tex !== null) {
          const math: TexMath = { tex, delim: el.getAttribute('display') === 'block' ? '$$' : '$' }
          add({ t: 'ref', text: tex.trim(), s: c.sz ? { sz: c.sz } : {}, math }, el)
          continue
        }
      }
      // a picture a Markdown file names by an address, ours copied (see docx/away.ts): one item again
      const away = c.paste ? outsidePicture(el.getAttribute('data-oe-pic'), el.getAttribute('data-oe-alt')) : null
      // (it stands for the element whole: only for one that holds those words and nothing else)
      if (away && Array.from(el.childNodes).every((k) => k.nodeType !== 1) && cleanAlt(textOf(el)) === cleanAlt(awayWords(away))) {
        const linked = el.getAttribute('data-oe-linked') !== null && c.href
        const { mk } = styleOf(el, c)
        ;(cur ?? para()).runs.push({ t: 'img', target: '', w: 0, h: 0, ...away, ...(linked ? { href: c.href } : {}), ...(mk ? { mk } : {}) } as Inline)
        continue
      }
      if (el.tagName === 'IMG' && rich) {
        const src = (el.getAttribute('src') ?? '').trim()
        const words = c.paste || file ? '' : altWords(el, c)
        const data = (DATA_IMG.test(src) && src.length <= MAX_IMG) || !!read.picture?.(src)
        if (data) {
          const st = el.style
          const img = { t: 'img', target: data ? src : '', w: lengthPt(el.getAttribute('width') ?? st.width), h: lengthPt(el.getAttribute('height') ?? st.height), alt: el.getAttribute('alt') || undefined, ...(c.href && !c.paste ? { href: c.href } : {}) } as Extract<Inline, { t: 'img' }>
          // (a file's: only one the document can hold, so what the reading says and what the view shows are one)
          if (!file || dataPicture(src, img.w, img.h)) add(img, el)
        } else if (words) add(toRun(words, c), el)
        else if (c.paste && read.outside) {
          // (a picture of a page that is gone or cannot be read from here: ours copied without its bytes, any `blob:`)
          // (a picture bullet is a mark of the text: its alternative text says it)
          const lost = el.getAttribute('data-oe-mark') === null && (el.getAttribute('data-oe-own') !== null || /^blob:/i.test(src))
          const run = pastedPicture(el, src, c, read.outside, lost)
          if (run) add(run, el)
        }
        continue
      }
      if (el.tagName === 'TABLE' && tables) {
        cur = null
        // (its caption is a paragraph before it)
        const before = out.length
        for (const k of Array.from(el.childNodes)) if (k.nodeType === 1 && (k as HElement).tagName === 'CAPTION') walk({ nodeType: 1, textContent: null, childNodes: [k] }, styleIn(el, c, layout), list, depth, pre, listId)
        if (c.paste) for (const p of out.slice(before)) p.caption = true
        cur = null
        if (layout && laysOut(el)) {
          const tc = styleIn(el, c, true)
          const within = new Map<HElement, HElement>()
          for (const tr of tableRows(el, within)) {
            const part = within.get(tr)
            for (const cell of cellsOf(tr)) {
              walk(cell, styleIn(cell, styleIn(tr, part ? styleIn(part, tc, true) : tc, true), true), list, depth, pre, listId)
              cur = null
            }
          }
          continue
        }
        const border = /^\s*[1-9]/.test(el.getAttribute('border') ?? '') || styledBorder(el.getAttribute('style') ?? '')
        const table = tableOf(el, c, rich, layout, file ? { ...read, place: placeOf(el, place) } : { hidden, picture: read.picture, outside: read.outside, cells: read.cells, align: (c.look && alignIn(el, c.look(el))) || undefined })
        // (of a file, a table that shows no cell is none: it is not in the document, so a save leaves it alone)
        if (!file || table.some((row) => row.length)) out.push({ runs: [], table, ...(border ? { border } : {}), ...(read.cells ? { cols: columnsOf(el, table) } : {}), ...(file ? { el: el as LElement } : {}) })
        continue
      }
      if (el.tagName === 'TD' || el.tagName === 'TH') {
        if (cur && (cur as PastedPara).runs.length) add(toRun('\t', c), el)
        walk(el, styleIn(el, c, layout), list, depth, pre, listId)
        continue
      }
      const st = styleIn(el, c, layout)
      if (file ? isBlock(el as LElement) : PASTED_BLOCK.has(el.tagName)) {
        const outer = place
        if (file) place = placeOf(el, place)
        const outerAlign = align
        // (a row read as a line of text is of no cell's alignment)
        if (c.look && el.tagName !== 'TR') align = alignIn(el, c.look(el)) ?? align
        const isList = el.tagName === 'UL' || el.tagName === 'OL'
        const nextList = el.tagName === 'UL' ? 'bullet' : el.tagName === 'OL' ? 'number' : list
        const nextDepth = isList ? depth + 1 : depth
        let made: PastedPara | undefined
        const box = !!c.paste && PASTED_BOX.test(el.tagName)
        const own = c.paste ? (box || el.tagName === 'P' ? waits(cur) : null) : cur && cur === item && (file ? ITEM_BOX : ITEM_TEXT).test(el.tagName) ? emptyItem() : null
        if (own) {
          own.runs.length = 0
          if (file && place !== NOWHERE) own.place = place
          if (c.paste) made = own
          if (align) own.align = align
        } else if (file ? OWN_PARA.test(el.tagName) : !isList && !ROWS.test(el.tagName)) {
          const h = /^H([1-6])$/.exec(el.tagName)
          made = para({ heading: h ? Number(h[1]) : undefined, list: el.tagName === 'LI' ? nextList ?? 'bullet' : undefined, level: el.tagName === 'LI' && depth > 1 ? Math.min(8, depth - 1) : undefined })
          if (box) boxes.add(made)
          if (el.tagName === 'LI') {
            item = made
            if (listId) made.listId = listId
          }
          if (el.tagName === 'LI' && olStart?.depth === depth) {
            made.start = olStart.n
            olStart = null
          }
          if (read.from) made.el = el as LElement
          const own = c.paste ? readOwnPara(el.getAttribute('data-oe-p')) : undefined
          if (own) made.own = own
        } else if (file) {
          // (a box of others is a paragraph only for what text is directly in it)
          cur = null
        } else endText()
        if (el.tagName === 'OL') {
          // (a blank `start` is none, as in a browser; `Number` would read it as 0)
          const n = Number(el.getAttribute('start')?.trim() || 1)
          // (every one: two lists one after the other are two lists, the second counting from 1 again)
          olStart = { depth: nextDepth, n: Number.isInteger(n) && n >= 0 && n <= 32767 ? n : 1 }
        }
        const around = host
        if (c.paste && el.tagName === 'LI') host = made!
        walk(el, st, nextList, nextDepth, !c.paste && (pre || el.tagName === 'PRE'), isList ? {} : listId)
        host = around
        // a Word list paragraph: "mso-list: l0 level2 lfo1"
        const mso = made && !made.list && !made.heading ? msoLevel(css) : null
        if (made && mso) {
          made.list = NUMBERED.test(markers.get(made) ?? '') ? 'number' : 'bullet'
          if (Number(mso[1]) > 1) made.level = Math.min(8, Number(mso[1]) - 1)
        }
        // (an empty first block leaves the item waiting for its text)
        cur = own && cur === own ? waits(own) : null
        place = outer
        align = outerAlign
        continue
      }
      const part = (file ? PARTS : PASTED_PARTS).has(el.tagName) && !INLINE.test(cssOf(el).display ?? '')
      const outerAlign = align
      if (part) {
        endText()
        if (c.look) align = alignIn(el, c.look(el)) ?? align
      }
      walk(el, st, list, depth, pre, listId)
      if (part) endText()
      align = outerAlign
    }
  }
  /** what follows is a paragraph of its own (one with nothing in it yet waits on: the item of `<li><center>`) */
  const endText = () => {
    if (rich && !file && cur?.runs.some((r) => r.t !== 'text' || r.text !== ' ')) cur = null
  }
  const markers = new Map<PastedPara, string>()
  walk(root, base, undefined, 0, false)
  // A `<br>` that ends a paste is no line of it when it is the browser's mark, or stands after a block (as the mark does
  // in what other programs write).
  const { br, alone, mark } = (lastBr as { br: Inline; alone: boolean; mark: boolean } | null) ?? {}
  if (br) {
    const text = (p: PastedPara) => p.table || p.runs.some((r) => r.t !== 'text' || /[^ ]/.test(r.text))
    let at = out.length - 1
    while (at > 0 && !text(out[at])) at--
    const { runs } = out[at]
    const i = runs.indexOf(br)
    // (`<br><br>`: the first one is alone, the last one follows a line)
    if (i >= 0 && runs.slice(i + 1).every((r) => r.t === 'text' && r.text === ' ') && (i ? mark && runs.slice(0, i).some((r) => text({ runs: [r] })) : alone && out.slice(0, at).some(text))) {
      if (i) runs.splice(i)
      else out.splice(at)
    }
  }
  // trim whitespace-only edges
  const trimEnd = (p: PastedPara) => {
    p.runs = p.runs.filter((r) => r.t !== 'text' || r.text)
    // (white space can be several runs: before `</body>` and after it)
    for (let last = p.runs[p.runs.length - 1]; last?.t === 'text' && !(last.text = last.text.replace(kept.has(last) ? /(\n) +$/ : /() +$/, '$1')); last = p.runs[p.runs.length - 1]) {
      p.runs.pop()
      if (!file) break
    }
  }
  for (const p of out) {
    const first = p.runs[0]
    if (first?.t === 'text' && !kept.has(first)) first.text = first.text.replace(/^ +/, '')
    trimEnd(p)
    // A line break that ends a block ends its last line, and no line comes after it (in a document one does): `a<br>` is
    // one line, `<p><br></p>` an empty one.
    const last = p.runs[p.runs.length - 1]
    if (last?.t !== 'text' || !last.text.endsWith('\n')) continue
    last.text = last.text.slice(0, -1)
    // (a file's empty line made by no block of its own, as of a `<div>`: the element is where its `<br>` stands)
    const br = read.from?.get(last) as LElement | undefined
    trimEnd(p)
    // (a save asks where it stands: it is of this paragraph, though it is read as no line of it)
    if (br?.nodeType === 1 && br.tagName === 'BR') p.br = br
    if (!p.runs.length) {
      p.blank = last.d ?? {}
      p.el ??= br?.parent
    }
  }
  const empty = (p: PastedPara) => !p.runs.length && !p.table && !p.atom && !p.blank
  // (a box that held other blocks, or nothing: it shows no line)
  if (boxes.size) {
    let n = 0
    for (const p of out) if (!boxes.has(p) || !empty(p)) out[n++] = p
    out.length = n
  }
  // an item left out here (all it holds is a list, or a heading) is still counted: its list goes on from the next one.
  // (Counted in one pass, and the rest looked through once: a mail can hold any number of such lists)
  const counted = new Map<object, number>()
  let lead = 0
  for (; lead < out.length && empty(out[lead]); lead++) {
    const { listId, start } = out[lead]
    const n = listId && (start ?? counted.get(listId))
    if (listId && n !== undefined) counted.set(listId, Math.min(32767, n + 1))
  }
  out.splice(0, lead)
  // (nothing stands under an item that is not there)
  const there = new Set(out)
  for (const p of out) if (p.under && !there.has(p.under)) delete p.under
  for (const p of out) {
    if (!counted.size) break
    const n = p.listId && counted.get(p.listId)
    if (n === undefined) continue
    p.start ??= n
    counted.delete(p.listId!)
  }
  while (out.length && empty(out[out.length - 1])) out.pop()
  return out
}

/** the text of the page's `<style>` elements */
function styleSheets(root: HNode): string[] {
  const out: string[] = []
  const todo: HNode[] = [root]
  while (todo.length) {
    const n = todo.pop()!
    if ((n as HElement).tagName === 'STYLE') out.push((n as { css?: string }).css ?? n.textContent ?? '')
    // (in the page's order: of two rules that count the same, the later one holds)
    else for (const k of Array.from(n.childNodes).reverse()) if (k.nodeType === 1) todo.push(k)
  }
  return out
}

/** the rows of a table (its TR elements, not those of tables inside its cells); `within`: gets the THEAD, TBODY or TFOOT each is in */
function tableRows(table: HElement, within?: Map<HElement, HElement>): HElement[] {
  const rows: HElement[] = []
  const find = (n: HNode) => {
    for (const k of Array.from(n.childNodes)) {
      if (k.nodeType !== 1) continue
      const t = (k as HElement).tagName
      if (t === 'TR') {
        rows.push(k as HElement)
        if (n !== table) within?.set(k as HElement, n as HElement)
      } else if (t === 'THEAD' || t === 'TBODY' || t === 'TFOOT') find(k)
    }
  }
  find(table)
  return rows
}

const cellsOf = (tr: HElement): HElement[] => Array.from(tr.childNodes).filter((k): k is HElement => k.nodeType === 1 && ((k as HElement).tagName === 'TD' || (k as HElement).tagName === 'TH'))

/** a width as an attribute or a style says it */
function widthOf(el: HElement): PastedWidth {
  for (const v of [el.style.width, el.getAttribute('width')]) {
    const part = /^\s*(\d+(?:\.\d*)?|\.\d+)\s*%\s*$/.exec(v ?? '')
    if (part && Number(part[1]) > 0) return { part: Math.min(1, Number(part[1]) / 100) }
    // (more than any paper is wide says no more than that)
    const pt = Math.min(lengthPt(v), 10_000)
    if (pt) return { pt }
  }
  return {}
}

/** the widths of the columns of `table`, read as `rows`: those of its `<col>`, else of the first cell in each that is of this column alone and has one */
function columnsOf(table: HElement, rows: PastedCell[][]): PastedWidth[] {
  // (what no cell of so many rows says, none of a long table does)
  rows = rows.slice(0, 1000)
  const cols: PastedWidth[] = []
  const add = (times: number, w: PastedWidth) => {
    for (let i = 0; i < times && cols.length < 1000; i++) cols.push(w)
  }
  const count = (el: HElement) => Math.max(1, Math.min(1000, parseInt(el.getAttribute('span') ?? '1', 10) || 1))
  for (const k of Array.from(table.childNodes) as HElement[]) {
    if (k.nodeType !== 1) continue
    if (k.tagName === 'COL') add(count(k), widthOf(k))
    else if (k.tagName === 'COLGROUP') {
      const own = Array.from(k.childNodes).filter((c): c is HElement => c.nodeType === 1 && (c as HElement).tagName === 'COL')
      // (a group has columns of its own, or says how many it is)
      for (const c of own) add(count(c), { ...widthOf(k), ...widthOf(c) })
      if (!own.length) add(count(k), widthOf(k))
    }
  }
  if (cols.some((w) => w.pt || w.part)) return cols
  const taken: boolean[][] = []
  const out: PastedWidth[] = []
  const all = tableRows(table).map(cellsOf)
  rows.forEach((row, r) => {
    let g = 0
    row.forEach((c, i) => {
      while (taken[r]?.[g]) g++
      for (let y = r; y < Math.min(rows.length, r + c.rowSpan); y++) for (let x = g; x < g + c.colSpan; x++) (taken[y] ??= [])[x] = true
      const w = c.colSpan === 1 && !out[g] ? widthOf(all[r][i]) : {}
      if (w.pt || w.part) out[g] = w
      g += c.colSpan
    })
  })
  return Array.from(out, (w) => w ?? {})
}

/** `read`: a file's, whose rows and cells that are not shown are left out and whose empty cells have a paragraph */
function tableOf(table: HElement, c: Ctx, rich: boolean, layout: boolean, read: Read): PastedCell[][] {
  const file = !!(read.from || read.special)
  const span = (el: HElement, name: string, max: number) => Math.max(1, Math.min(max, parseInt(el.getAttribute(name) ?? '1', 10) || 1))
  const own = !!read.cells
  /** the look text takes from a part of the table; its background is the cell's */
  const within = (el: HElement, base: Ctx): Ctx => (own ? { ...styleIn(el, base, true), box: base.box } : styleIn(el, base, layout))
  const back = (el: HElement | undefined) => el && (hex((c.look?.(el) ?? el.style).backgroundColor, c.paste) ?? hex(el.getAttribute('bgcolor'), c.paste))
  // (asked once: a browser reads a style anew each time)
  const whole = own ? back(table) : undefined
  const fills = new Map<HElement, string | undefined>()
  const partBack = (el: HElement | undefined) => {
    if (el && !fills.has(el)) fills.set(el, back(el))
    return el && fills.get(el)
  }
  const tc = within(table, c)
  // (a file's rows and cells that are not shown, by themselves or by the part of the table they are in, are left out)
  const shown = (el: HElement) => !file || !read.hidden!(el)
  const parts = new Map<HElement, HElement>()
  return tableRows(table, parts).filter((tr) => shown(tr) && (!parts.has(tr) || shown(parts.get(tr)!))).map((tr) => {
    const part = parts.get(tr)
    const rc = hides(tr) || (part && hides(part)) ? { ...tc, hidden: true } : tc
    const around = back(tr) ?? (own ? partBack(part) ?? whole : undefined)
    return cellsOf(tr).filter(shown).map((el) => {
      const says = (x: HElement | undefined) => x && c.look && alignIn(x, c.look(x))
      const align = (says(el) ?? says(tr) ?? says(part) ?? read.align) || undefined
      const fill = back(el) ?? around
      const cc = within(el, rc)
      // (what is around the table is not behind the text of a cell with a color of its own)
      if (own && fill) cc.hl = cc.box = undefined
      // a table inside a cell comes out as lines of text
      const paras = convert(el, cc, rich, false, layout, file ? { ...read, place: placeOf(el, read.place!) } : { hidden: read.hidden, picture: read.picture, outside: read.outside, ...(align ? { align } : {}) })
      if (file && !paras.length) paras.push({ runs: [], el: el as LElement })
      return { colSpan: span(el, 'colspan', 64), rowSpan: span(el, 'rowspan', 1000), paras, ...(fill ? { fill } : {}), ...(file ? { el: el as LElement } : {}) }
    })
  })
}

export interface HtmlSheetMerge {
  r0: number
  c0: number
  r1: number
  c1: number
}

export interface HtmlSheet {
  name?: string
  rows: string[][]
  merges: HtmlSheetMerge[]
}

/**
 * Plain text of an HTML subtree (cell, caption, or the page around its tables), keeping <br> and block breaks as newlines.
 * With `onTable`, each data table is handed over with the text since the one before it, and the text after the last is returned.
 */
function plainCellText(root: HNode, onTable?: (table: HElement, before: string) => void): string {
  let parts: string[] = []
  const tidy = () =>
    parts
      .join('')
      .replace(/[ \r\f\u00a0]+/g, ' ')
      .replace(/ *\t */g, '\t')
      .replace(/ *\n */g, '\n')
      .replace(/\n+/g, '\n')
      .trim()
  const walk = (n: HNode, depth: number, pre: boolean) => {
    if (depth > MAX_HTML_DEPTH) return
    if (n.nodeType === 3) {
      if (n.textContent) parts.push(pre ? n.textContent : n.textContent.replace(/\s+/g, ' '))
      return
    }
    if (n.nodeType !== 1) return
    const tag = (n as HElement).tagName
    if (SKIP.has(tag) || tag === 'XML') return
    // (a single-column table that lays out the page is read through)
    if (tag === 'TABLE' && onTable && !laysOut(n as HElement)) {
      onTable(n as HElement, tidy())
      parts = []
      return
    }
    if (tag === 'BR') {
      parts.push('\n')
      return
    }
    if (tag === 'TR') {
      if (parts.length && !parts[parts.length - 1].endsWith('\n')) parts.push('\n')
      let firstCell = true
      for (const k of Array.from(n.childNodes)) {
        if (k.nodeType === 1 && ((k as HElement).tagName === 'TD' || (k as HElement).tagName === 'TH')) {
          if (!firstCell) parts.push('\t')
          firstCell = false
          for (const child of Array.from(k.childNodes)) walk(child, depth + 2, pre)
        } else if (k.nodeType !== 3 || k.textContent?.trim()) {
          walk(k, depth + 1, pre)
        }
      }
      if (parts.length && !parts[parts.length - 1].endsWith('\n')) parts.push('\n')
      return
    }
    const block = PASTED_BLOCK.has(tag)
    if (block && parts.length && !parts[parts.length - 1].endsWith('\n')) parts.push('\n')
    for (const k of Array.from(n.childNodes)) walk(k, depth + 1, pre || tag === 'PRE')
    if (block && parts.length && !parts[parts.length - 1].endsWith('\n')) parts.push('\n')
  }
  for (const k of Array.from(root.childNodes)) walk(k, 0, false)
  return tidy()
}

const textRows = (text: string): string[][] =>
  text
    .split('\n')
    .map((l) => [l.trim()])
    .filter(([l]) => l)

/**
 * Extracts top-level HTML tables into spreadsheet sheets (one sheet per <table>, with colspan/rowspan merges).
 * The text around them is kept as rows: above the table it comes before, or below the last one.
 */
export function htmlToSheets(html: string): HtmlSheet[] {
  const root = parseHtml(html)
  const tables: { table: HElement; above: string[][] }[] = []
  const rest = textRows(plainCellText(root, (table, before) => tables.push({ table, above: textRows(before) })))
  if (!tables.length) return [{ rows: rest, merges: [] }]
  return tables.map(({ table, above }, i) => {
    const caption = Array.from(table.childNodes).find((k): k is HElement => k.nodeType === 1 && (k as HElement).tagName === 'CAPTION')
    const title = caption ? plainCellText(caption) : ''
    const name = (caption ? title : table.getAttribute('data-sheet-name') ?? table.getAttribute('title') ?? '').trim() || undefined
    const trs = tableRows(table)
    // a caption that does not fit a sheet name is kept whole
    const rows = title.length > 31 || /[\\/?*[\]:\n]/.test(title) ? [...above, ...textRows(title)] : above
    const top = rows.length
    const merges: HtmlSheetMerge[] = []
    // exclusive row index until which column c is covered by a rowspan from above
    const coveredUntil: number[] = []
    trs.forEach((tr, r) => {
      const row: string[] = []
      let c = 0
      const skipCovered = () => {
        while ((coveredUntil[c] ?? 0) > r) {
          row[c] = ''
          c++
        }
      }
      for (const td of cellsOf(tr)) {
        skipCovered()
        const wantAcross = Math.max(1, Math.min(100, parseInt(td.getAttribute('colspan') ?? '1', 10) || 1))
        // stop before any column already covered by a rowspan above so emitted merges never overlap
        let across = 1
        while (across < wantAcross && !((coveredUntil[c + across] ?? 0) > r)) across++
        const wantDown = Math.max(1, Math.min(10_000, parseInt(td.getAttribute('rowspan') ?? '1', 10) || 1))
        const down = Math.min(wantDown, trs.length - r)
        row[c] = plainCellText(td)
        for (let i = 1; i < across; i++) row[c + i] = ''
        if (down > 1) for (let i = 0; i < across; i++) coveredUntil[c + i] = r + down
        if (across > 1 || down > 1) merges.push({ r0: top + r, c0: c, r1: top + r + down - 1, c1: c + across - 1 })
        c += across
      }
      skipCovered()
      rows.push(row)
    })
    if (i === tables.length - 1) for (const row of rest) rows.push(row)
    return { ...(name ? { name } : {}), rows, merges }
  })
}

// ---------------------------------------------------------------- DOM-free parser (worker)

/** where a node of the light parser stands in the text it is read from */
export interface LElement extends HElement {
  childNodes: LNode[]
  parent?: LElement
  /** the start tag (`from`..`inner`), what it holds, the end tag (`innerEnd`..`to`; empty when the file leaves it out) */
  from: number
  inner: number
  innerEnd: number
  to: number
  /** a `<style>`'s text (it is not a text node: nothing of it is read as the page's) */
  css?: string
}
export interface LText extends HNode {
  nodeType: 3
  textContent: string
  childNodes: []
  parent?: LElement
  /** the stretches of the source the text is read from, as [from, to, from, to…] */
  segs: number[]
}
export type LNode = LElement | LText

const VOID = new Set(['AREA', 'BASE', 'BR', 'COL', 'EMBED', 'HR', 'IMG', 'INPUT', 'KEYGEN', 'LINK', 'META', 'PARAM', 'SOURCE', 'TRACK', 'WBR'])
/** content is text up to the end tag (only TEXTAREA's is shown) */
const RAW = new Set(['SCRIPT', 'STYLE', 'TEXTAREA', 'TITLE', 'XMP', 'IFRAME', 'NOEMBED', 'NOFRAMES', 'NOSCRIPT'])
const HEAD_CONTENT = new Set(['BASE', 'LINK', 'META', 'NOSCRIPT', 'SCRIPT', 'STYLE', 'TEMPLATE', 'TITLE'])
/** start tags that end an open paragraph */
const ENDS_P = new Set([
  'ADDRESS', 'ARTICLE', 'ASIDE', 'BLOCKQUOTE', 'DD', 'DETAILS', 'DIV', 'DL', 'DT', 'FIELDSET', 'FIGCAPTION', 'FIGURE', 'FOOTER', 'FORM',
  'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'HEADER', 'HGROUP', 'HR', 'LI', 'MAIN', 'MENU', 'NAV', 'OL', 'P', 'PRE', 'SECTION', 'TABLE', 'UL',
])
const SCOPE = ['TABLE', 'TD', 'TH', 'CAPTION', 'HTML', 'TEMPLATE', 'OBJECT', 'BUTTON']
const HEADING = /^H[1-6]$/

/** HTML 4 Latin-1 entities, U+00A0 to U+00FF */
const ENTITY = /&(?:#(\d{1,7})|#[xX]([0-9a-fA-F]{1,6})|([A-Za-z][A-Za-z0-9]{1,31}));?/g

/** what a character reference stands for; itself when it is none */
function entity(m: string, dec?: string, hx?: string, name?: string): string {
  if (name) return namedEntity(name, m.endsWith(';')) ?? m
  const cp = dec ? Number(dec) : parseInt(hx!, 16)
  return cp > 0 && cp <= 0x10ffff && (cp < 0xd800 || cp > 0xdfff) ? String.fromCodePoint(cp) : '�'
}

export function decodeEntities(s: string): string {
  if (!s.includes('&')) return s
  return s.replace(ENTITY, entity)
}

/** the decoded characters of `html[from, to)`, each with the stretch of the source that stands for it */
export function sourceChars(html: string, from: number, to: number): { c: string; s: number; e: number }[] {
  const out: { c: string; s: number; e: number }[] = []
  const raw = html.slice(from, to)
  let at = 0
  const plain = (end: number) => {
    for (; at < end; at++) out.push({ c: raw[at], s: from + at, e: from + at + 1 })
  }
  for (const m of raw.matchAll(ENTITY)) {
    plain(m.index)
    const c = entity(m[0], m[1], m[2], m[3])
    if (c === m[0]) continue
    // (a character of two units: the second takes nothing of the source)
    for (let k = 0; k < c.length; k++) out.push({ c: c[k], s: from + (k ? m.index + m[0].length : m.index), e: from + m.index + m[0].length })
    at = m.index + m[0].length
  }
  plain(raw.length)
  return out
}

/** inline `style` declarations, camel-cased like CSSStyleDeclaration's properties */
function parseStyle(css: string | null): HStyle {
  const st: Record<string, string> = {}
  if (!css) return st
  for (const decl of css.split(';')) {
    const k = decl.indexOf(':')
    if (k < 0) continue
    const prop = decl.slice(0, k).trim().toLowerCase()
    const v = decl.slice(k + 1).replace(/!\s*important\s*$/i, '').trim()
    if (!v) continue
    st[prop.replace(/-([a-z])/g, (_, ch: string) => ch.toUpperCase())] = v
    if (prop === 'background') {
      const c = /#[0-9a-f]{3}(?:[0-9a-f]{3})?\b|rgba?\([^()]*\)/i.exec(v)
      if (c) st.backgroundColor ??= c[0]
    }
  }
  return st as HStyle
}

const ATTR = /([^\s"'<>/=]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+)))?/g

export function element(tagName: string, attrText: string, from = -1, inner = -1): LElement {
  const attrs = new Map<string, string>()
  for (const m of attrText.matchAll(ATTR)) {
    const name = m[1].toLowerCase()
    if (!attrs.has(name)) attrs.set(name, decodeEntities(m[2] ?? m[3] ?? m[4] ?? ''))
  }
  return { nodeType: 1, tagName, textContent: null, childNodes: [], from, inner, innerEnd: inner, to: inner, style: parseStyle(attrs.get('style') ?? null), getAttribute: (n) => attrs.get(n.toLowerCase()) ?? null }
}

/**
 * A forgiving HTML parser for where there is no DOMParser (the worker): elements, text and entities, with the
 * end tags HTML lets a file leave out (paragraphs, list items, table rows and cells, the head). `file`: of a file to be
 * saved, where `</body>` and `</html>` end nothing: what follows them is still in the body, as browsers read it.
 */
export function parseHtml(html: string, file = false): LElement {
  const root = element('#ROOT', '', 0, 0)
  root.innerEnd = root.to = html.length
  const stack: LElement[] = [root]
  const top = () => stack[stack.length - 1]
  /** where the tag being read begins (and, an end tag, where it ends): what it closes ends there */
  let tagAt = 0
  let tagEnd = 0
  /** the body and the page that were closed: they stay open (`file`) */
  const closed = new Set<LElement>()
  const popTo = (k: number, ended?: LElement) => {
    while (stack.length > Math.max(k, 1)) {
      const el = stack.pop()!
      if (closed.has(el)) continue
      el.innerEnd = tagAt
      el.to = el === ended ? tagEnd : tagAt
    }
  }
  /** closes the nearest open `tags` element, unless one of `until` comes first */
  const closeIn = (tags: string[], until: string[]) => {
    for (let k = stack.length - 1; k > 0; k--) {
      const t = stack[k].tagName
      if (tags.includes(t)) return popTo(k)
      if (until.includes(t)) return
    }
  }
  const leaveHead = () => closeIn(['HEAD'], [])
  const text = (raw: string, at: number) => {
    if (!raw) return
    if (/\S/.test(raw)) leaveHead()
    const t = decodeEntities(raw)
    const parent = top()
    const last = parent.childNodes[parent.childNodes.length - 1] as LText | undefined
    if (last?.nodeType === 3) {
      last.textContent += t
      last.segs.push(at, at + raw.length)
    } else parent.childNodes.push({ nodeType: 3, textContent: t, childNodes: [], parent, segs: [at, at + raw.length] })
  }
  const open = (tag: string, attrText: string, inner: number) => {
    if (!HEAD_CONTENT.has(tag) && tag !== 'HEAD' && tag !== 'HTML') leaveHead()
    if (ENDS_P.has(tag)) closeIn(['P'], SCOPE)
    if (tag === 'LI') closeIn(['LI'], [...SCOPE, 'UL', 'OL'])
    else if (tag === 'DD' || tag === 'DT') closeIn(['DD', 'DT'], [...SCOPE, 'DL'])
    else if (tag === 'TR') closeIn(['TR'], ['TABLE', 'THEAD', 'TBODY', 'TFOOT'])
    else if (tag === 'TD' || tag === 'TH') closeIn(['TD', 'TH'], ['TR', 'TABLE'])
    else if (tag === 'THEAD' || tag === 'TBODY' || tag === 'TFOOT') closeIn(['THEAD', 'TBODY', 'TFOOT'], ['TABLE'])
    else if (tag === 'OPTION') closeIn(['OPTION'], ['SELECT'])
    else if (HEADING.test(tag) && HEADING.test(top().tagName)) popTo(stack.length - 1)
    const el = element(tag, attrText, tagAt, inner)
    el.parent = top()
    el.parent.childNodes.push(el)
    // nested deeper than a browser's own parser allows: what follows stays at this depth
    if (!VOID.has(tag) && stack.length < MAX_HTML_DEPTH) stack.push(el)
    return el
  }
  const n = html.length
  let i = html.charCodeAt(0) === 0xfeff ? 1 : 0
  while (i < n) {
    const lt = html.indexOf('<', i)
    if (lt < 0) {
      text(html.slice(i), i)
      break
    }
    text(html.slice(i, lt), i)
    tagAt = i = lt
    if (html.startsWith('<!--', i)) {
      const e = html.indexOf('-->', i + 4)
      i = e < 0 ? n : e + 3
      continue
    }
    const next = html[i + 1]
    if (next === '!' || next === '?') {
      const e = html.indexOf('>', i)
      i = e < 0 ? n : e + 1
      continue
    }
    const end = next === '/'
    const nameAt = i + (end ? 2 : 1)
    const m = /^[A-Za-z][^\s/>]*/.exec(html.slice(nameAt, nameAt + 64))
    if (!m) {
      text('<', i)
      i++
      continue
    }
    // the tag ends at the first ">" outside a quoted attribute value
    let j = nameAt + m[0].length
    for (let q = ''; j < n; j++) {
      const ch = html[j]
      if (q) {
        if (ch === q) q = ''
      } else if (ch === '"' || ch === "'") q = ch
      else if (ch === '>') break
    }
    const tag = m[0].toUpperCase()
    const attrText = html.slice(nameAt + m[0].length, j)
    i = Math.min(j + 1, n)
    if (end) {
      tagEnd = i
      for (let k = stack.length - 1; k > 0; k--) if (stack[k].tagName === tag) {
        const el = stack[k]
        if (!file || (tag !== 'BODY' && tag !== 'HTML')) popTo(k, el)
        else {
          popTo(k + 1)
          if (!closed.has(el)) [el.innerEnd, el.to] = [tagAt, tagEnd]
          closed.add(el)
        }
        break
      }
      continue
    }
    const el = open(tag, attrText, i)
    if (RAW.has(tag)) {
      const close = new RegExp(`</${tag}[\\s/>]`, 'ig')
      close.lastIndex = i
      const e = close.exec(html)
      const content = html.slice(i, e ? e.index : n)
      if (tag === 'TEXTAREA') {
        const shown = content.replace(/^\r?\n/, '')
        text(shown, i + content.length - shown.length)
      }
      if (top() === el) stack.pop()
      el.innerEnd = i + content.length
      if (tag === 'STYLE') el.css = content
      i = e ? (html.indexOf('>', e.index) + 1 || n) : n
      el.to = i
    } else if (tag === 'PRE' || tag === 'LISTING') {
      // a newline right after the start tag is not content
      if (html[i] === '\r') i++
      if (html[i] === '\n') i++
    }
  }
  tagAt = n
  popTo(1)
  return root
}

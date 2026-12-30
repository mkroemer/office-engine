import { awayLabel } from '../../core/docx/away'
import type { Cur, RowBreak, RowUnits } from './rowcut'
import { gone, goneBlock, goneParagraph, goneRow } from '../../core/docx/hidden'
import { cloneElement, Fragment, isValidElement, memo, useMemo, useRef, useState, type CSSProperties, type PointerEvent as RPointerEvent, type ReactNode } from 'react'
import { autoInk, cssColor, runFill } from '../../core/color'
import { effectOf, fontFeatures } from '../../core/docx/charlook'
import type { DiagramModel, Float, Block, Border, Inline, ListMarker, Paragraph, ParaStyle, RunStyle, Table, TableCell, TexMath, TrackMark } from '../../core/docx/types'
import { momentOf, timeText } from '../../core/comments'
import { bordered, joinedAt, borderRoom, framed, type Framed } from '../../core/docx/borders'
import { overFont, scriptParts, wholeLook } from '../../core/docx/scripts'
import { markOnly } from '../../core/docx/sections'
import { CHANGED_FILL, shownIn } from '../../core/docx/spec'
import { spacingTrim } from './paginate'
import { beside, spaceOf } from '../../core/docx/spacing'
import { columnWidths } from '../../core/docx/table-fit'
import { isHidden, shownCell, shownRows, tableFrame, tableSide } from '../../core/docx/table-look'
import { headerRows, headingLevel, listItem, listPlaces, type ListPlace } from '../../core/docx/structure'
import { pictureKey } from './own-pictures'
import { lineRatio } from './line-height'
import { markAttr, tabPieces, tabsAttr } from './tabs'
import { texToMathml } from '../../core/math/tex'
import { mathEl } from '../common/math'
import { anchorName, openHref } from '../../core/url'
import type { DocumentClient } from '../../core/worker/client'
import { chartUrl } from '../common/chart'
import { useIsoLayoutEffect, useMediaUrl } from '../common/hooks'
import { DiagramView, PicView } from '../pptx/Slide'
import { framesOf, groupElement, grown, pictureElement, turnedSize } from '../../core/docx/shapes'
import { FloatOnPage } from './float'
import { WordArtView } from './wordart'
import { dict } from '../../core/dict'
import { en, type Strings } from '../strings/en'
import { gapsOf, gridOf, type Gap, type GridCell } from './tables'
import { drawnKey } from './walk'
import { highlight, languageOf, type Token } from '../../core/syntax'
import { sizeObserver } from '../common/dom'

export interface RenderCtx {
  client: DocumentClient
  /** 0-based page index, -1 while measuring */
  page: number
  pages: number
  /** what a PAGE / NUMPAGES field shows on this page (absent: the page's place and the count) */
  field?: (kind: 'PAGE' | 'NUMPAGES', instr: string | undefined) => string
  measuring: boolean
  editable: boolean
  /** the spaces of two paragraphs are added up (see `DocxMeta`) */
  addSpace?: boolean
  /** for paper and the web page: headings are heading elements, bookmarks are ids, links to them are followed */
  web?: boolean
  /** shown again (a header row on a later page): no id and no heading element a second time */
  repeat?: boolean
  /** in a table cell */
  cell?: boolean
  /** in the text box of a heading: a heading element cannot hold another */
  inHeading?: boolean
  /** a header or footer: it is on every page, its headings are none of the document's */
  edge?: boolean
  /** the notes are shown: a mark leads to its own (read only) */
  notes?: boolean
  /** before the id of the note a mark leads to */
  noteId?: string
  /** drawing a note, by its `data-note`: its own mark leads back to the reference ('' while it is measured) */
  noteBack?: string
  /** editing: a column edge of the top-level table `bi` was dragged */
  colResize?: (bi: number, cols: number[]) => void
  /** UI texts (tooltips); English when absent */
  t?: Strings
  /** the size (pt) and the font of text that says none */
  sz?: number
  font?: string
}

/** tooltip of a tracked change */
const tcTitle = (ctx: RenderCtx, tc: TrackMark, date: boolean) => {
  const t = ctx.t ?? en
  const what = tc.k === 'ins' ? t.docx.inserted : t.docx.deleted
  const at = date && timeText(momentOf(tc.date, tc.utc), t.locale)
  return `${tc.author ? t.docx.changeBy(what, tc.author) : what}${at ? ` · ${at}` : ''}`
}

const pt = (v: number | undefined) => (v ? `${+v.toFixed(2)}pt` : undefined)

const UNDERLINE_STYLE: Record<string, CSSProperties['textDecorationStyle']> = dict({
  double: 'double', dotted: 'dotted', dottedHeavy: 'dotted', dash: 'dashed', dashedHeavy: 'dashed', dashLong: 'dashed',
  wave: 'wavy', wavyHeavy: 'wavy', wavyDouble: 'wavy',
})

const TRACK_COLORS = ['#c0392b', '#1a73e8', '#188038', '#a142f4', '#e37400', '#00838f', '#d01884', '#5f6368']

const authorSlot = new Map<string, number>()

/** one colour per author of tracked changes, given in the order authors are met (as Word does): the first 8 differ */
export function authorColor(author: string | undefined): string {
  const k = author ?? ''
  let i = authorSlot.get(k)
  if (i === undefined) authorSlot.set(k, (i = authorSlot.size))
  return TRACK_COLORS[i % TRACK_COLORS.length]
}

/**
 * `run`'s style as a tracked change: inserted text underlined, deleted text struck through, in the author's colour,
 * with the lines the text has of its own (struck-through text inserted is still struck through). One style for all
 * the lines: solid, as the change's. (Longhands only, here and in `runCss`: React warns when a run's style changes
 * and has both a shorthand and one of its longhands.)
 */
function trackCss(tc: TrackMark, run: CSSProperties): CSSProperties {
  const color = authorColor(tc.author)
  const own = String(run.textDecorationLine ?? '').split(' ').filter((x) => x && x !== 'none')
  const line = tc.k === 'ins' ? 'underline' : 'line-through'
  return { ...run, color, textDecorationLine: [...new Set([...own, line])].join(' '), textDecorationColor: color, textDecorationStyle: 'solid' }
}

/** the fill of a cell of a row, or column, that was put in or deleted: Word's light blue and pink, over its own */
const tint = (tc: TrackMark | null | undefined) => tc && `linear-gradient(${CHANGED_FILL[tc.k]}, ${CHANGED_FILL[tc.k]})`

/**
 * The color of automatic text over a fill, for the element with the fill: white on a dark one, black on a light one.
 * The text inside inherits it, so the nearest fill behind a run counts (the caret is as the text is).
 */
export const inkOver = (fill: string | undefined): CSSProperties => {
  const ink = autoInk(fill)
  return ink ? { color: ink, caretColor: ink } : {}
}

/** `usual`: the size (pt) of text that says none (Word's own, 10, where the document says none) */
export function runCss(s: RunStyle | undefined, usual = 10, text?: string): CSSProperties {
  const css: CSSProperties = {}
  if (!s) return css
  if (s.b) css.fontWeight = 700
  else if (s.b === false) css.fontWeight = 400
  if (s.i) css.fontStyle = 'italic'
  else if (s.i === false) css.fontStyle = 'normal'
  const u = s.u && s.u !== 'none'
  const deco = [u ? 'underline' : '', (s.strike || s.dstrike) && !struckApart(s) ? 'line-through' : ''].filter(Boolean).join(' ')
  if (deco) css.textDecorationLine = deco
  else if (s.u === 'none' || s.strike === false) css.textDecorationLine = 'none'
  if (u && UNDERLINE_STYLE[s.u!]) css.textDecorationStyle = UNDERLINE_STYLE[s.u!]
  if (s.dstrike && !struckApart(s)) css.textDecorationStyle = 'double'
  if (u && s.uc) css.textDecorationColor = cssColor(s.uc)
  // colors of the model come from the file, a peer or the clipboard: `background` would load a url() in one
  if (s.color) css.color = cssColor(s.color)
  else Object.assign(css, inkOver(runFill(s)))
  if (s.sz) css.fontSize = `${s.va ? s.sz * 0.65 : s.sz}pt`
  // (the line of a run is as high as its font's lines are: see `.de-p` in the style sheet)
  if (s.font) Object.assign(css, { fontFamily: s.font, '--docx-ratio': lineRatio(s.font, s.b, s.i) })
  if (s.hl || s.shd) css.background = cssColor(s.hl ?? s.shd)
  if (s.va) css.verticalAlign = s.va === 'sup' ? 'super' : 'sub'
  if (s.caps) css.textTransform = 'uppercase'
  if (s.smallCaps) css.fontVariant = 'small-caps'
  if (s.spacing) css.letterSpacing = `${s.spacing}pt`
  // (the text of a document has neither, see `.de-doc`, unless the run asks)
  const set = fontFeatures(s, s.sz ?? usual, text)
  if (set.kerning) css.fontKerning = 'normal'
  if (set.ligatures) css.fontVariantLigatures = 'common-ligatures'
  // (raised letters make their line higher, as in Word; smaller ones are raised from where they stand)
  if (s.pos) css.verticalAlign = s.va ? `calc(${s.va === 'sup' ? 0.51 : -0.31}em + ${s.pos}pt)` : `${s.pos}pt`
  if (s.em) Object.assign(css, emphasis(s.em))
  const fx = effectOf(s)
  if (fx) {
    if (fx.ink) css.color = fx.ink
    if (fx.line) Object.assign(css, { WebkitTextStroke: `${fx.line}em currentColor`, WebkitTextFillColor: 'transparent' })
    if (fx.under) css.textShadow = fx.under.map(([x, y, c]) => `${x}em ${y}em ${c}`).join(', ')
  }
  return css
}

const emphasis = (em: NonNullable<RunStyle['em']>): CSSProperties => ({
  textEmphasis: em === 'circle' ? 'open circle' : em === 'comma' ? 'filled sesame' : 'filled dot',
  // (in turned text the sides have other names, see `.de-turn`)
  textEmphasisPosition: em === 'underDot' ? 'var(--de-under, under)' : 'var(--de-over, over)',
})
/** the line through the text is not the color of the one under it: it is drawn by an element of its own (CSS has one color for both) */
const struckApart = (s: RunStyle) => !!s.uc && !!s.u && s.u !== 'none' && (!!s.strike || !!s.dstrike)

/**
 * The box around a run (w:bdr). It takes no room of the line: what it adds on a side goes off its margin there. `l`,
 * `r`: the text before or after it has the same box, which goes on around it.
 */
function runBoxCss(b: Border, l: boolean, r: boolean): CSSProperties {
  const line = `${b.w}pt ${b.style} ${cssColor(b.color) ?? 'currentColor'}`
  const space = b.space ?? 0
  const out = `${-(b.w + space)}pt`
  return {
    // (sides of the line, not of the page: the text of a cell can be turned)
    borderBlock: line,
    paddingBlock: `${space}pt`,
    ...(l ? {} : { borderInlineStart: line, paddingInlineStart: `${space}pt`, marginInlineStart: out }),
    ...(r ? {} : { borderInlineEnd: line, paddingInlineEnd: `${space}pt`, marginInlineEnd: out }),
    boxDecorationBreak: 'clone',
    WebkitBoxDecorationBreak: 'clone',
  }
}
/** the sides ('l', 'r') on which the run beside run `i` has the same box */
function boxSides(runs: Inline[], i: number): string {
  const own = JSON.stringify(boxOf(runs[i]))
  const same = (step: number) => {
    let k = i + step
    // (a run with nothing in it is not between the two)
    while (runs[k]?.t === 'text' && !(runs[k] as { text: string }).text) k += step
    const b = boxOf(runs[k])
    return !!b && JSON.stringify(b) === own
  }
  return `${same(-1) ? 'l' : ''}${same(1) ? 'r' : ''}`
}
const boxOf = (x: Inline | undefined): Border | undefined => (x && (x.t === 'text' || x.t === 'ref' || x.t === 'field') ? x.s.bdr : undefined)
/** the style of a run with its box, `sides` of which its neighbours go on with */
const boxed = (css: CSSProperties, s: RunStyle, sides = ''): CSSProperties => (s.bdr ? { ...css, ...runBoxCss(s.bdr, sides.includes('l'), sides.includes('r')) } : css)

/** a letter, a number or a sign, with the marks that belong to it: what has an emphasis mark */
const MARKED = /([\p{L}\p{N}\p{S}]\p{M}*)/u
/** the marks of `text-emphasis`, half as large as the text */
const MARK = { dot: '\u2022', underDot: '\u2022', circle: '\u25e6', comma: '\ufe45' } as const

/**
 * Text with a mark at each letter that takes no room of its line, for lines of an exact height: `text-emphasis` makes a
 * line higher. (Elements in the line, not boxes: a line is broken where it is without them.)
 */
function marked(node: ReactNode, em: NonNullable<RunStyle['em']>): ReactNode {
  if (Array.isArray(node)) return node.map((x, i) => <Fragment key={i}>{marked(x as ReactNode, em)}</Fragment>)
  // (text of another script and text between tabs are elements in it)
  if (isValidElement<{ children?: ReactNode }>(node)) return cloneElement(node, {}, marked(node.props.children, em))
  if (typeof node !== 'string' || !MARKED.test(node)) return node
  return node.split(MARKED).map((t, i) => (i % 2 ? <span key={i} className="de-em" data-em={MARK[em]} data-under={em === 'underDot' ? '' : undefined}>{t}</span> : t))
}

/** the text of a run (as `inScripts` has it) as it is drawn, where its look needs elements inside. `exact`: in a line of an exact height */
function letters(s: RunStyle, node: ReactNode, exact?: boolean): ReactNode {
  const text = exact && s.em ? marked(node, s.em) : node
  return struckApart(s) ? <span style={{ textDecorationLine: 'line-through', textDecorationStyle: s.dstrike ? 'double' : 'solid', textDecorationColor: 'currentcolor' }}>{text}</span> : text
}

/**
 * The text of a run with the characters of other scripts in their fonts and sizes: the style of all of it, and what
 * goes in it. `show` draws a stretch of it (`alone`: all of it).
 */
function inScripts(text: string, s: RunStyle, show: (text: string, alone?: boolean) => ReactNode = (t) => t, exact?: boolean): [RunStyle, ReactNode] {
  const parts = scriptParts(text, s)
  if (!parts || parts.length === 1) return [parts?.[0].s ?? s, show(text, true)]
  return [
    s,
    parts.map((p, i) => {
      const joins = fontFeatures(p.s, 0, text.slice(p.from, p.to)).ligatures
      const css: CSSProperties = {
        // (a part of another font has lines as high as that font's, as in the PDF; but not in a line of an exact height)
        ...(p.s.font !== s.font ? { fontFamily: p.s.font, ...(p.s.font && !exact ? { '--docx-ratio': lineRatio(p.s.font, p.s.b, p.s.i) } : {}) } : {}),
        // (the run's ligatures go by all of its text)
        ...(joins !== fontFeatures(s, 0, text).ligatures ? { fontVariantLigatures: joins ? 'common-ligatures' : 'no-common-ligatures' } : {}),
        ...(p.s.sz !== s.sz ? { fontSize: runCss(p.s).fontSize } : {}),
        ...(!p.s.b !== !s.b ? { fontWeight: p.s.b ? 700 : 400 } : {}),
        ...(!p.s.i !== !s.i ? { fontStyle: p.s.i ? 'italic' : 'normal' } : {}),
      }
      const drawn = show(text.slice(p.from, p.to))
      return <Fragment key={i}>{Object.keys(css).length ? <span style={css}>{drawn}</span> : drawn}</Fragment>
    }),
  ]
}

/**
 * The look of the guide text of a ruby in one piece: a text of the style sheet is not cut by its scripts, so it is that
 * of the script most of its letters are of, with the fonts of the others after its own.
 */
function guideLook(text: string, s: RunStyle): RunStyle {
  const parts = scriptParts(text, s) ?? []
  const most = new Map<RunStyle, number>()
  for (const p of parts) most.set(p.s, (most.get(p.s) ?? 0) + p.to - p.from)
  const [first, ...rest] = [...most].sort((a, b) => b[1] - a[1]).map(([look]) => look)
  return first ? { ...first, font: rest.reduce((font, look) => overFont(font, look.font), first.font) } : wholeLook(s)
}

/**
 * The line spacing of a paragraph, for the rule of `.de-p`: what multiplies the height its fonts give a line, or the
 * height a line has at least. An exact height is the line's own.
 */
function lineSpacing(ps: ParaStyle): CSSProperties {
  if (ps.line && ps.lineRule === 'exact') return { lineHeight: `${ps.line}pt` }
  const least = ps.line && ps.lineRule === 'atLeast' ? ps.line : 0
  // (both are said: a paragraph in a text box takes neither from the one around the box)
  return { '--docx-lh': least ? 1 : (ps.line ?? 1), '--docx-least': `${least}pt` } as CSSProperties
}

/**
 * A line box of the browser is at least as high as the paragraph's own font makes one, whatever is in it: text in a
 * smaller size than the document's, or in a font of lower lines, would stand in lines higher than the PDF's. So the
 * paragraph takes the look of the text of its lowest line, and what says no size or font of its own gets the
 * document's back (`.de-p[data-strut]`). Undefined where the document's look is the lowest.
 */
function strutFont(p: Paragraph, ctx: RenderCtx): CSSProperties | undefined {
  if (!ctx.sz) return undefined
  const usual = ctx.font ?? ''
  const high = (sz: number, font: string, b?: boolean, i?: boolean) => sz * (font ? lineRatio(font, b, i) : 1)
  let low = high(ctx.sz, usual)
  let out: CSSProperties | undefined
  for (const x of p.runs) {
    // (what else stands in a paragraph has a size of its own, or sets its text by the paragraph's)
    if (x.t !== 'text' && x.t !== 'field' && x.t !== 'ref') return undefined
    if (x.t !== 'field' && !x.text) continue
    const sz = x.s.sz ?? ctx.sz
    const font = x.s.font ?? usual
    const h = high(sz, font, x.s.b, x.s.i)
    if (h >= low - 0.01) continue
    low = h
    out = { fontSize: `${sz}pt`, ...(font ? ({ fontFamily: font, '--docx-ratio': lineRatio(font, x.s.b, x.s.i) } as CSSProperties) : {}) }
  }
  // (a list number that says no size would shrink with it)
  return p.marker && !p.marker.s.sz ? undefined : out
}

/**
 * Lines of an exact height are that high whatever is in them. A line box of the browser holds the paragraph's own font
 * at that height, and the runs' beside it: of another font or size they stand a little higher or lower on the same
 * baseline, and the line grows. So the runs take no height of their own (`EXACT`), each in the middle of its letters, and
 * the paragraph has the font of its text (of several sizes, one in the middle), so that they are inside its line.
 */
function exactFont(p: Paragraph): CSSProperties | undefined {
  if (p.ps.lineRule !== 'exact' || !p.ps.line) return undefined
  const text = p.runs.filter((x): x is Extract<Inline, { t: 'text' | 'field' | 'ref' }> => x.t === 'field' || ((x.t === 'text' || x.t === 'ref') && !!x.text))
  if (!text.length) return {}
  // (raised or lowered text is smaller, and in the line of the text beside it)
  const own = (text.some((x) => !x.s.va) ? text.filter((x) => !x.s.va) : text).flatMap((x) => scriptParts(x.t === 'field' ? '1' : x.text, x.s)?.map((part) => part.s) ?? [x.s])
  const sizes = [...new Set(own.map((s) => (s.sz ? `${s.sz}pt` : EXACT.fontSize)))]
  return { fontSize: sizes.length > 1 ? `calc((min(${sizes}) + max(${sizes})) / 2)` : sizes[0], fontFamily: own[0].font ?? EXACT.fontFamily }
}
/** the look of the runs in such a line, but for what they say themselves: the document's font, not the paragraph's */
const EXACT = { lineHeight: 0, fontSize: 'var(--docx-size, inherit)', fontFamily: 'var(--docx-font, inherit)' } as const
/** (raised text is moved in it: what stands higher on a line makes it grow; emphasis marks are drawn by the elements inside, see `marked`) */
const inExact = (css: CSSProperties, exact: boolean | undefined, s?: RunStyle): CSSProperties =>
  exact ? { ...EXACT, ...css, ...(s?.pos ? { verticalAlign: s.va && (s.va === 'sup' ? 'super' : 'sub'), position: 'relative', bottom: `${s.pos}pt` } : {}), ...(s?.em ? { textEmphasis: undefined } : {}) } : css
/** (what has lines of its own in it: the font only) */
const objExact = (exact: boolean | undefined): CSSProperties => (exact ? { fontSize: EXACT.fontSize, fontFamily: EXACT.fontFamily } : {})

/** the space above and below a paragraph (pt), numbers of their own: a block is drawn again only when one of them changes */
export interface Space {
  above?: number
  below?: number
}

/** The space around `b` between its neighbours, as `spaceOf` says it (`cell`: they are those of a table cell). */
export function spaceAround(b: Block | undefined, prev: Block | undefined, next: Block | undefined, add: boolean | undefined, cell?: boolean): Space {
  if (b?.t !== 'p') return {}
  const { before, after } = spaceOf(b, prev, next, add, cell)
  return { above: before, below: after }
}

function paraCss(ps: ParaStyle, { above, below }: Space): CSSProperties {
  // 'distribute': justified, and the last line is stretched as well (text-align-last does it where the browser knows it)
  const dist = ps.align === 'distribute'
  // (the indents are those of the start and the end of the line: of a right-to-left paragraph the start is its right.) One
  // below zero takes the paragraph out past the margin: a margin of the element, as there is no padding below zero
  const [left, right] = (ps.bidi ? [ps.indR, ps.indL] : [ps.indL, ps.indR]).map((v) => v ?? 0)
  const css: CSSProperties = {
    paddingTop: pt(above),
    paddingBottom: pt(below),
    paddingLeft: pt(Math.max(0, left)),
    paddingRight: pt(Math.max(0, right)),
    ...(left < 0 ? { marginLeft: pt(left) } : {}),
    ...(right < 0 ? { marginRight: pt(right) } : {}),
    textIndent: pt(ps.indFirst),
    // (one of no alignment of its own begins at its start: the right of a right-to-left one, whatever is around it says)
    textAlign: dist ? 'justify' : ((ps.align ?? (ps.bidi ? 'right' : undefined)) as CSSProperties['textAlign']),
    ...(dist ? { textAlignLast: 'justify' as const } : {}),
    ...lineSpacing(ps),
  }
  if (ps.shd) css.background = cssColor(ps.shd)
  return css
}

/**
 * The box of a paragraph's borders and its shading: drawn under the text by its `::before`, whose place and lines these
 * are (`.de-boxed`). It stands inside the space before and after the paragraph and between its indents, the lines out
 * past them by their distance from the text; the text stays where it is without borders. Paragraphs one below the
 * other with the same borders share one (`frame`, see `framed`). `first`, `last`: the parts of one that a page break cuts.
 */
function paraBoxCss(p: Paragraph, frame: Framed, css: CSSProperties, first: boolean, last: boolean): CSSProperties {
  const { ps } = p
  const { joinTop, joinBottom, hang } = frame
  const line = (x: ParaStyle['bTop']) => (x ? `${x.w}pt ${x.style} ${cssColor(x.color) ?? 'currentColor'}` : 'none')
  const side = (x: ParaStyle['bLeft'], ind: number | undefined, out: number) => `${+(Math.max(0, ind ?? 0) - out - (x ? x.w + (x.space ?? 0) : 0)).toFixed(3)}pt`
  // (of a right-to-left paragraph the start is its right, see `paraCss`)
  const [indL, indR] = ps.bidi ? [ps.indR, ps.indL] : [ps.indL, ps.indR]
  const room = borderRoom(ps, joinTop, joinBottom)
  const [above, below] = [css.paddingTop ?? '0pt', css.paddingBottom ?? '0pt']
  return {
    paddingTop: room.top ? `calc(${above} + ${room.top}pt)` : css.paddingTop,
    paddingBottom: room.bottom ? `calc(${below} + ${room.bottom}pt)` : css.paddingBottom,
    background: undefined,
    '--docx-box': `${first && !joinTop ? above : '0pt'} ${side(ps.bRight, indR, hang.r)} ${last && !joinBottom ? below : '0pt'} ${side(ps.bLeft, indL, -hang.l)}`,
    '--docx-box-fill': css.background ?? 'none',
    '--docx-box-t': first ? line(joinTop ? ps.bBetween : ps.bTop) : 'none',
    '--docx-box-r': line(ps.bRight),
    '--docx-box-b': last && !joinBottom ? line(ps.bBottom) : 'none',
    '--docx-box-l': line(ps.bLeft),
  } as CSSProperties
}

/** how a block stands in the box of its borders, as a string: a block is drawn again only when it changes ('': no borders) */
export function frameOf(blocks: readonly Block[], i: number): string {
  const f = framed(blocks, i)
  return f ? `${+f.joinTop} ${+f.joinBottom} ${f.hang.l} ${f.hang.r}` : ''
}
/** which neighbours are in one box with block `i`, as `frameOf` has it ('': no borders): what its height depends on */
export const joinsOf = (blocks: readonly Block[], i: number): string => {
  const p = blocks[i]
  return p?.t === 'p' && bordered(p.ps) ? joinedAt(blocks, i).map(Number).join(' ') : ''
}
const readFrame = (s: string): Framed => {
  const [t, b, l, r] = s.split(' ').map(Number)
  return { joinTop: !!t, joinBottom: !!b, hang: { l, r } }
}

function Img({ ctx, target, w, h, alt, own }: { ctx: RenderCtx; target: string; w: number; h: number; alt?: string; own?: string }) {
  const url = useMediaUrl(ctx.client, target, !ctx.measuring)
  const size = { width: `${w}pt`, height: `${h}pt` }
  if (ctx.measuring || !url) return <span className="de-img-missing" style={{ ...size, borderStyle: 'none' }} />
  if (url === 'unsupported') {
    return (
      <span className="de-img-missing" style={size} title={target}>
        {target.split('.').pop()?.toUpperCase()} image
      </span>
    )
  }
  const img = <img src={url} data-oe-own={own} alt={alt ?? ''} style={{ ...size, verticalAlign: 'bottom', display: 'inline-block' }} draggable={false} />
  // (in a table cell a picture wider than the cell is cut at its edge, see `.de-tbl .de-pic`: not over the next cell)
  return ctx.cell ? <span className="de-pic" style={{ width: size.width }}>{img}</span> : img
}

/** the alternative texts of a drawing and of what it holds, as one label */
const labelOf = (...texts: (string | undefined)[]) => [...new Set(texts.filter(Boolean))].join(', ') || undefined

/** of a frame of shapes: in a table cell it is cut at the cell's edge as a picture is (see `.de-tbl .de-cut`) */
const shapeClass = (ctx: RenderCtx) => (ctx.cell ? 'de-ddgm de-cut' : 'de-ddgm')

/** a drawing of a `w:pict` beside its picture, at its own size */
function Beside({ ctx, d }: { ctx: RenderCtx; d: DiagramModel }) {
  return (
    <span className={shapeClass(ctx)} style={{ width: d.box.w, height: d.box.h }}>
      {!ctx.measuring && <DiagramView el={d} client={ctx.client} live />}
    </span>
  )
}

/**
 * A picture: its bitmap, or, where more than that is drawn of it, what a slide draws of such a picture, or the whole
 * group it stands in. The picture itself comes first in the page: it is what a selection is drawn round.
 */
function Picture({ ctx, x }: { ctx: RenderCtx; x: Extract<Inline, { t: 'img' }> }) {
  const group = ctx.measuring ? undefined : groupElement(x)
  const el = ctx.measuring || x.group ? undefined : pictureElement(x)
  const own = pictureKey(ctx.client, x)
  const rot = x.group ? undefined : x.look?.rot
  const room = turnedSize(x.w, x.h, rot)
  const boxed = !!(el || x.group || x.beside || rot)
  const shown = x.hidden ? null : !boxed ? (
    <Img ctx={ctx} target={x.target} w={x.w} h={x.h} alt={x.alt} own={own} />
  ) : (
    <span className="de-pic" style={{ width: `${room.w}pt`, height: `${room.h}pt` }} role="img" aria-label={labelOf(x.alt, ...(x.group?.alts ?? [])) ?? ''}>
      {/* (while measuring, a turned picture is the room it takes) */}
      {rot && ctx.measuring ? null : el ? (
        <PicView el={el} client={ctx.client} live own={own} />
      ) : group ? (
        <DiagramView el={group} client={ctx.client} live own={{ at: x.group!.first, key: own }} />
      ) : x.group ? null : (
        <Img ctx={ctx} target={x.target} w={x.w} h={x.h} alt={x.alt} own={own} />
      )}
    </span>
  )
  if (!x.beside) return shown
  return (
    <>
      {x.beside.before && <Beside ctx={ctx} d={x.beside.before} />}
      {shown}
      {x.beside.after && <Beside ctx={ctx} d={x.beside.after} />}
    </>
  )
}

/**
 * A text box: its shapes, drawn as a slide's, and each text over its shape. A box that grows with its text is drawn at
 * the height the text takes; the others keep their size, and what does not fit is cut.
 */
function TextBoxView({ x, ctx, obj, exact }: { x: Extract<Inline, { t: 'box' }>; ctx: RenderCtx; obj: Record<string, unknown>; exact?: boolean }) {
  const host = useRef<HTMLSpanElement>(null)
  const frames = framesOf(x)
  const grows = frames.length === 1 && frames[0].grow ? frames[0] : undefined
  const [tall, setTall] = useState(0)
  const watched = !!grows && !!x.drawing && !ctx.measuring
  useIsoLayoutEffect(() => {
    const el = host.current
    if (!el || !watched) return
    const read = () => setTall(el.offsetHeight)
    read()
    const seen = sizeObserver(el, read)
    seen.observe(el)
    return () => seen.disconnect()
  }, [watched])
  const drawing = x.drawing && grows && tall > (x.h * 4) / 3 + 1 ? grown(x.drawing, grows, tall).drawing : x.drawing
  let at = 0
  return (
    <span {...obj} ref={host} className="de-tbox" {...(labelOf(x.alt, ...(x.alts ?? [])) ? { role: 'group', 'aria-label': labelOf(x.alt, ...(x.alts ?? [])) } : {})} style={{ ...objExact(exact), width: x.w ? `${x.w}pt` : undefined, ...(grows || !x.h ? { minHeight: `${x.h}pt` } : { height: `${x.h}pt` }) }}>
      {drawing && !ctx.measuring && (
        <span className="de-ddgm de-draw" style={{ width: drawing.w, height: drawing.h }}>
          <DiagramView el={drawing} client={ctx.client} live />
        </span>
      )}
      {frames.map((f, k) => {
        const [l, t, r, b] = f.margins
        const [il, it, ir, ib] = f.ins
        // (the shape's text rectangle; turned with the shape, and upside down with one mirrored top to bottom)
        const area = { width: x.w ? Math.max(0, f.box.w - l - r) : undefined, height: Math.max(0, f.box.h - t - b) }
        const turn = (f.box.rot ?? 0) + (f.box.flipV ? 180 : 0)
        const style: CSSProperties = {
          ...(f.grow
            ? { position: 'relative', margin: `${t}px 0 ${b}px ${l}px`, width: area.width, minHeight: area.height }
            : { position: 'absolute', left: f.box.x + l, top: f.box.y + t, ...area, overflow: 'hidden' }),
          padding: `${it}px ${ir}px ${ib}px ${il}px`,
          justifyContent: f.anchor === 'ctr' ? 'safe center' : f.anchor === 'b' ? 'safe flex-end' : undefined,
          ...(f.vert ? { writingMode: f.vert === 'vert270' ? 'sideways-lr' : 'vertical-rl' } : {}),
          ...(turn % 360 ? { transform: `rotate(${turn}deg)`, transformOrigin: `${f.box.w / 2 - l}px ${f.box.h / 2 - t}px` } : {}),
          ...(f.color ? { color: cssColor(f.color), caretColor: cssColor(f.color) } : inkOver(f.fill)),
        }
        const from = at
        at += f.n
        return (
          <span key={k} className="de-tframe" style={style}>
            {x.blocks.slice(from, at).map((b, i, all) => (
              <BlockView key={from + i} block={b} ctx={ctx} {...spaceAround(b, beside(all, i, -1), beside(all, i, 1), ctx.addSpace)} frame={frameOf(all, i)} />
            ))}
          </span>
        )
      })}
    </span>
  )
}

/** what a shape draws: its shapes with the WordArt of their group over them, or its own WordArt */
function ShapeView({ x, ctx }: { x: Extract<Inline, { t: 'shape' }>; ctx: RenderCtx }) {
  if (!x.diagram) return x.wm ? <WordArtView wm={x.wm} w={x.w} h={x.h} /> : null
  return (
    <>
      <DiagramView el={x.diagram} client={ctx.client} live />
      {x.arts?.map(({ wm, box }, i) => (
        <span key={i} style={{ position: 'absolute', left: box.x, top: box.y, width: box.w, height: box.h }}>
          <WordArtView wm={wm} w={(box.w * 3) / 4} h={(box.h * 3) / 4} />
        </span>
      ))}
    </>
  )
}

/**
 * A shape that floats over or behind the text is shown where the PDF has it, and takes no room in the line. One the text
 * goes around or above and below is shown in the line, as a floating picture with that wrapping is.
 */
const floating = (x: Extract<Inline, { t: 'shape' }>): x is Extract<Inline, { t: 'shape' }> & { fl: Float } => !!(x.diagram || x.wm) && !x.label && x.fl?.wrap === 'none'

/**
 * A TeX formula, drawn by the browser from its MathML (selectable, read by screen readers, printed); the TeX rides
 * along as an annotation. A formula that cannot be drawn shows its source, its reason as the tooltip.
 */
function MathView({ math, sz, attrs, style, exact }: { math: TexMath; sz?: number; exact?: boolean; attrs: { title?: string }; style: CSSProperties }) {
  const display = math.delim === '$$'
  const { node, error } = useMemo(() => texToMathml(math.tex, display), [math.tex, display])
  return (
    <span {...attrs} className="de-math" data-display={display ? '' : undefined} data-error={error ? '' : undefined} title={error ?? attrs.title} style={{ color: style.color, fontWeight: style.fontWeight, background: style.background, ...objExact(exact), ...(sz ? { fontSize: `${sz}pt` } : {}) }}>
      {mathEl(node)}
    </span>
  )
}

/** a code block longer than this is shown without colors */
const CODE_COLORED = 50_000

interface CodeTokens {
  toks: Token[]
  /** where each token starts in the paragraph's text */
  starts: number[]
}

/**
 * the colors of a code paragraph's text, worked out once per paragraph and text (an edit makes a new paragraph; its
 * unchanged lines come from the tokenizer's cache)
 */
const codeCache = new WeakMap<Paragraph, { key: string; r: CodeTokens | null }>()

function codeTokens(p: Paragraph): CodeTokens | null {
  // objects count as one character, as they do for the caret
  const text = p.runs.map((x) => (x.t === 'text' ? x.text : '\uFFFC')).join('')
  const key = `${p.code}\u0000${text}`
  const hit = codeCache.get(p)
  if (hit?.key === key) return hit.r
  let r: CodeTokens | null = null
  if (languageOf(p.code) && text.length <= CODE_COLORED) {
    const toks = highlight(p.code, text, CODE_COLORED)
    const starts: number[] = []
    let at = 0
    for (const t of toks) {
      starts.push(at)
      at += t[1].length
    }
    r = { toks, starts }
  }
  codeCache.set(p, { key, r })
  return r
}

/** the colored pieces of the text [a, b) of a code paragraph: only drawn, the run stays as it is */
function codePieces(c: CodeTokens, a: number, b: number): ReactNode[] {
  const { toks, starts } = c
  let lo = 0
  let hi = toks.length - 1
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1
    if (starts[mid] <= a) lo = mid
    else hi = mid - 1
  }
  const out: ReactNode[] = []
  for (let k = lo; k < toks.length && starts[k] < b; k++) {
    const [cls, t] = toks[k]
    const s = Math.max(a, starts[k])
    const e = Math.min(b, starts[k] + t.length)
    if (e <= s) continue
    const piece = t.slice(s - starts[k], e - starts[k])
    out.push(cls ? <span key={k} className={`de-tk-${cls}`}>{piece}</span> : piece)
  }
  return out
}

/** the text of the run has a line under or through it (its own, or a tracked change's): a browser draws none under a tab */
const lined = (x: Inline) => (x.t === 'text' || x.t === 'ref') && (!!x.tc || (!!x.s.u && x.s.u !== 'none') || !!x.s.strike || !!x.s.dstrike)

/**
 * The tabs of the paragraph are laid out (see tabs.ts), each an element of its own: it holds a tab to a place of the
 * page, or tabs the browser would not put or draw as Word does. It sets tab stops; it is indented (the default tab
 * stops count from the text margin, the browser's from where the text starts, and a hanging indent is a stop); or a
 * tab has a line under or through it. (The tabs of a code block stay the browser's, as in an editor of code: its
 * colored text is not cut at its tabs.)
 */
function tabsLaidOut(p: Paragraph): boolean {
  let tab = false
  let line = false
  for (const x of p.runs) {
    if (x.t === 'ref' && x.ptab) return true
    if ((x.t !== 'text' && x.t !== 'ref') || !x.text.includes('\t')) continue
    tab = true
    line ||= lined(x)
  }
  if (!tab) return false
  return !!p.ps.tabs?.length || (p.code === undefined && (line || !!p.ps.indL || (p.ps.indFirst ?? 0) < 0))
}

/**
 * The text of a run as the elements it is drawn in: each tab one, and the text between them up to each line break, where
 * text can stand at a stop past the edge of the paragraph (it is moved there, see tabs.ts); else one.
 */
function tabbedParts(text: string, p: Paragraph, tabs: boolean): string[] {
  if (!tabs || text.length < 2 || !/[\t\n]/.test(text) || !(p.ps.tabs?.some((t) => t.a !== 'left' && t.a !== 'clear') || p.runs.some((x) => x.t === 'ref' && x.ptab))) return [text]
  return text.match(/\t|[^\t\n]*\n|[^\t\n]+/g)!
}

/** a note's mark while reading, where the view shows the notes: a link to its text (which the view follows itself) */
const noteLink = (ctx: RenderCtx, note: readonly string[] | undefined, named: object | undefined, child: ReactNode): ReactNode =>
  ctx.notes && note && !ctx.editable && !ctx.measuring ? (
    <a data-note-to={note[1]} role="link" tabIndex={0} {...named}>
      {child}
    </a>
  ) : (
    child
  )

/**
 * What a link of the file is around: a link in view mode. A place in the document has no `href` (the view goes there
 * itself, see `data-anchor`); a target that is not followed stays readable, as the address of a cell's link does.
 */
function linked(ctx: RenderCtx, target: string | undefined, child: ReactNode): ReactNode {
  if (!target || ctx.measuring || ctx.editable) return child
  const href = openHref(target)
  if (href)
    return (
      <a href={href} target="_blank" rel="noreferrer noopener">
        {child}
      </a>
    )
  const anchor = anchorName(target)
  return anchor ? (
    <a href={ctx.web ? `#${anchor}` : undefined} data-anchor={anchor} role="link" tabIndex={0}>
      {child}
    </a>
  ) : (
    <span title={target}>{child}</span>
  )
}

function InlineView({ x, ctx, o, pieces, tabs, box, exact }: { x: Inline; ctx: RenderCtx; o: number; pieces?: ReactNode[]; tabs?: boolean; box?: string; /** in lines of an exact height (see `exactFont`) */ exact?: boolean }): ReactNode {
  // an object inside a tracked change: outlined in the author's colour (dimmed when deleted)
  const objTc = x.t !== 'text' ? x.tc : undefined
  const obj = {
    'data-o': o,
    'data-obj': '',
    // (a picture, a text box or a drawn shape, not an object that reads as text: see `onDrawn` in edit/input.ts)
    'data-drawn': x.t === 'img' || x.t === 'box' || x.t === 'shape' ? '' : undefined,
    contentEditable: ctx.editable ? false : undefined,
    ...(x.t !== 'text' && x.cm ? { 'data-cm': x.cm.join(' ') } : {}),
    ...(objTc ? { 'data-tc': objTc.k, title: tcTitle(ctx, objTc, false) } : {}),
  } as const
  switch (x.t) {
    case 'text': {
      const tc = x.tc
      const [s, text] = inScripts(x.text, x.s, tabs ? (t) => tabPieces(t) : undefined, exact)
      const span = (
        <span
          data-o={o}
          lang={x.s.lang}
          style={boxed(inExact(tc ? trackCss(tc, runCss(s, ctx.sz, x.text)) : runCss(s, ctx.sz, x.text), exact, s), s, box)}
          data-cm={x.cm?.join(' ')}
          data-tc={tc?.k}
          title={tc ? tcTitle(ctx, tc, true) : undefined}
        >
          {letters(s, pieces ?? text, exact)}
        </span>
      )
      // a note's own mark leads back to where the note is called
      if (x.nm && ctx.noteBack !== undefined) {
        if (ctx.web) return <a href={`#noteref-${ctx.noteBack}`}>{span}</a>
        return (
          <button type="button" className="de-note-back" aria-label={(ctx.t ?? en).docx.backToMark(x.text)}>
            {span}
          </button>
        )
      }
      return linked(ctx, x.href, span)
    }
    case 'field': {
      const s = wholeLook(x.s)
      const v = ctx.field ? ctx.field(x.kind, x.instr) : x.kind === 'PAGE' ? (ctx.page >= 0 ? ctx.page + 1 : 1) : ctx.pages || 1
      return (
        <span {...obj} style={boxed(inExact(runCss(s, ctx.sz, String(v)), exact, s), s, box)}>
          {letters(s, String(v), exact)}
        </span>
      )
    }
    case 'ref': {
      if (x.math) return <MathView attrs={obj} math={x.math} style={runCss(x.s, ctx.sz)} sz={x.s.sz} exact={exact} />
      // (tabs of its own are counted over all of its text; text beside a tab is in an element, which can be moved to a stop past the edge)
      const [s, text] = (x.ptab || x.tabs) && tabs ? [wholeLook(x.s), tabPieces(x.text, x.ptab, x.tabs, true)] : inScripts(x.text, x.s, tabs ? (t, alone) => (alone || t.includes('\t') ? tabPieces(t, undefined, undefined, true) : <span>{t}</span>) : undefined, exact)
      // what the mark of a note says of it to a screen reader, on the link to it while reading
      const named =
        x.note && x.text && ctx.noteId !== undefined && !ctx.repeat
          ? { 'aria-label': (ctx.t ?? en).docx[x.note[0] === 'foot' ? 'footnote' : 'endnote'](x.text), 'aria-details': `${ctx.noteId}note-${x.note.join('-')}` }
          : undefined
      return noteLink(
        ctx,
        x.note,
        named,
        // (the reference of a note with a mark of its own shows nothing: the caret does not stop at it, a tracked change has no box around it)
        <span {...obj} lang={x.s.lang} data-note={x.note && !ctx.repeat ? x.note.join('-') : undefined} {...(named && !ctx.notes ? { role: 'doc-noteref', ...named } : {})} {...(x.note && !x.text ? { contentEditable: undefined } : {})} style={boxed(inExact(x.note && !x.text ? { ...runCss(s, ctx.sz), outline: 'none' } : runCss(s, ctx.sz, x.text), exact, s), s, box)}>
          {x.ruby ? (
            <span className={exact ? 'de-flat' : x.s.pos || x.s.va ? 'de-apart' : undefined}>
              <ruby style={{ whiteSpace: 'nowrap' }}>
                {letters(s, text)}
                {/* (drawn by the style sheet: it is not copied, and the End key does not stop at it) */}
                <rt style={runCss(guideLook(x.ruby.text, x.ruby.s), ctx.sz, x.ruby.text)} data-guide={x.ruby.text} />
              </ruby>
            </span>
          ) : (
            letters(s, text, exact)
          )}
        </span>,
      )
    }
    case 'img': {
      // (hidden: the run is there, and nothing of it is shown)
      if (x.hidden && !x.beside) return <span {...obj} />
      const img =
        x.away !== undefined ? (
          // (not in the document: a box with its alt text, the same wherever the page is drawn; nothing is fetched)
          <span className="de-away" role="img" aria-label={awayLabel({ alt: x.alt, away: x.away })} title={x.away.length > 200 ? `${x.away.slice(0, 200)}…` : x.away}>
            {awayLabel({ alt: x.alt, away: x.away })}
          </span>
        ) : (
          <Picture ctx={ctx} x={x} />
        )
      return (
        <span {...obj} style={exact ? EXACT : undefined}>
          {linked(ctx, x.href, img)}
        </span>
      )
    }
    case 'box':
      return x.hidden ? <span {...obj} /> : <TextBoxView x={x} ctx={ctx} obj={obj} exact={exact} />
    case 'shape': {
      if (x.rule) return <span {...obj} className="de-rule" style={{ width: `${x.rule.share * 100}%`, height: `${x.h}pt`, background: cssColor(x.rule.color) }} />
      // a chart drawn at its size (pt), else (and while measuring) its label in a box of that size
      const url = x.chart && !ctx.measuring ? chartUrl(x.chart, (x.w * 96) / 72, (x.h * 96) / 72) : ''
      if (url) return <img {...obj} src={url} alt={x.alt ?? x.label} style={{ width: `${x.w}pt`, height: `${x.h}pt`, verticalAlign: 'bottom', display: 'inline-block' }} draggable={false} />
      if (floating(x))
        return ctx.measuring ? (
          <span {...obj} />
        ) : (
          <FloatOnPage fl={x.fl} w={x.w} h={x.h} obj={obj} label={x.alt}>
            <ShapeView x={x} ctx={ctx} />
          </FloatOnPage>
        )
      // a diagram's shapes, as a slide shows them (while measuring, the room they take)
      if (x.diagram || (x.wm && x.w && x.h))
        return (
          <span {...obj} className={x.label ? 'de-ddgm' : shapeClass(ctx)} style={{ width: `${x.w}pt`, height: `${x.h}pt` }} {...(x.alt ? { role: 'img', 'aria-label': x.alt } : {})}>
            {!ctx.measuring && <ShapeView x={x} ctx={ctx} />}
          </span>
        )
      return x.label ? (
        <span {...obj} className="de-ph" style={{ width: `${x.w}pt`, height: `${x.h}pt` }}>
          {x.label}
        </span>
      ) : (
        <span {...obj} style={exact ? EXACT : undefined} />
      )
    }
  }
}

/** the bookmarks of the paragraphs in the blocks, at any depth */
function namesIn(blocks: Block[], into = new Set<string>()): Set<string> {
  for (const b of blocks) {
    if (b.t === 'p') {
      for (const name of b.bm ?? []) into.add(name)
      for (const x of b.runs) if (x.t === 'box') namesIn(x.blocks, into)
    } else if (b.t === 'tbl') for (const row of b.rows) for (const c of row.cells) namesIn(c.blocks, into)
  }
  return into
}

/** of the look of a run, what is drawn behind and through its text: a box in it does not take that over */
function inkCss(s: RunStyle | undefined): CSSProperties {
  const { background, textDecorationLine, textDecorationStyle } = runCss(s)
  return { background, textDecorationLine, textDecorationStyle }
}

/**
 * A list item's number or bullet, up to where its text starts: the hanging indent, when the number fits in it. A wider
 * one goes on to the next tab stop, and one centred takes half its width there: see `layoutMarkers`. The room it takes is
 * a box; what is around the box says whether a line may end after it.
 */
function MarkerView({ m, ps, editable, exact, usual }: { m: ListMarker; ps: ParaStyle; editable: boolean; exact?: boolean; usual?: number }) {
  const hang = m.tab && ps.indFirst && ps.indFirst < 0 ? -ps.indFirst : 0
  // (the space of w:suff is after the number, not part of what is aligned)
  const space = m.jc && !m.tab && m.text.endsWith(' ') ? ' ' : ''
  const [look, text] = inScripts(space ? m.text.slice(0, -1) : m.text, m.s, undefined, exact)
  return (
    <span className="de-marker" contentEditable={editable ? false : undefined}>
      <span
        className="de-marker-box"
        data-mark={m.tab ? markAttr(ps, hang) : m.jc === 'center' ? '' : undefined}
        style={{ ...objExact(exact), ...runCss(look, usual, m.text), minWidth: hang ? `${hang}pt` : undefined, ...(exact ? { lineHeight: 'inherit', marginBlock: `${-ps.line! / 2}pt` } : {}) }}
      >
        {m.jc ? (
          // (a box of no width: what is drawn behind and through the number is not that of the marker, but its own)
          <span className="de-marker-num" data-jc={m.jc}>
            <span style={inkCss(m.s)}>{text}</span>
          </span>
        ) : (
          text
        )}
        {space}
      </span>
    </span>
  )
}

/**
 * A paragraph whose last character is a line break ends in an empty line. The browser draws none, and takes the end of
 * the paragraph and the start of the next one for one place: an input method then writes over both (#603).
 */
function endsInBreak(p: Paragraph): boolean {
  for (let i = p.runs.length - 1; i >= 0; i--) {
    const x = p.runs[i]
    if (x.t === 'text' ? x.text : x.t !== 'shape' || x.label || x.chart || x.diagram || x.wm) return x.t === 'text' && x.text.endsWith('\n')
  }
  return false
}

/**
 * A paragraph, or the characters [from, to) of one split across pages: lines as the whole paragraph has them there.
 * A part after the first has no first-line indent, no space or border above; one before the last no space or border
 * below, its height the measured one (`height`, px), and its last line justified when the paragraph is.
 */
function ParaView({ p, ctx, pa, space, frame, from = 0, to, height, gone = goneParagraph(p), place }: { p: Paragraph; ctx: RenderCtx; pa?: string; space: Space; frame: string; from?: number; to?: number; height?: number; gone?: boolean; place?: string }) {
  const visible = p.runs.length > 0
  const style = { ...paraCss(p.ps, space), ...inkOver(p.ps.shd) }
  if (!visible) {
    style.fontSize = pt(p.markSz)
    if (p.markFont) Object.assign(style, { fontFamily: p.markFont, '--docx-ratio': lineRatio(p.markFont) })
  }
  // (a shape behind the text is behind the shading too: that one is not kept inside the paragraph)
  const boxed = frame && !markOnly(p) ? (p.ps.shd ? (p.runs.some((x) => 'fl' in x && x.fl?.behind) ? 'under' : 'shd') : '') : undefined
  if (boxed !== undefined) Object.assign(style, paraBoxCss(p, readFrame(frame), style, from === 0, to === undefined))
  // the mark left behind a page break takes no line of its page, as in the PDF (the caret still goes there)
  if (markOnly(p)) Object.assign(style, { height: 0, minHeight: 0, marginTop: 0, marginBottom: 0, paddingTop: 0, paddingBottom: 0 })
  const first = from === 0
  const last = to === undefined
  if (!first) style.paddingTop = style.textIndent = undefined
  if (!last) {
    style.paddingBottom = undefined
    style.boxSizing = 'border-box'
    style.height = height
  }
  const strut = visible ? exactFont(p) : undefined
  const exact = !!strut
  const low = visible && !exact ? strutFont(p, ctx) : undefined
  Object.assign(style, strut ?? low)
  // (nor does the caret go into one that is hidden whole)
  const editable = ctx.editable && pa !== undefined && !gone
  // (a shape over or behind the text is placed from its paragraph)
  // a paragraph mark that is a tracked change is shown: a pilcrow in the author's colour, after the last part
  const end = last ? p.end : undefined
  if (end) (style as Record<string, unknown>)['--docx-end'] = authorColor(end.author)
  // a code block: its text colored by its language (not while measuring: colors do not change the layout)
  const code = p.code !== undefined && !ctx.measuring ? codeTokens(p) : null
  const tabs = tabsLaidOut(p)
  // (a paragraph split across pages is one heading, or one item, at its first part)
  const outlined = ctx.web && first && !ctx.repeat
  const heading = first && !ctx.repeat && !ctx.edge && !ctx.measuring && !ctx.inHeading && p.runs.some((x) => x.t !== 'text' || !!x.text.trim()) ? headingLevel(p) : undefined
  // (a web page has heading elements, up to h6)
  const level = ctx.web && heading && heading <= 6 ? heading : 0
  const item = first && !heading && !ctx.repeat && place ? place.split(' ').map(Number) : undefined
  // (the web page has list elements made around its items, see `listElements`; a screen reader on the screen is told
  // by roles, as no element can be added where text is edited)
  const role = !ctx.web && item ? 'listitem' : heading && !level ? 'heading' : undefined
  // (the bookmarks of its text boxes are listed with its own: each is on the paragraph of the box)
  const inBoxes = outlined && p.bm ? namesIn(p.runs.flatMap((x) => (x.t === 'box' ? x.blocks : []))) : undefined
  const inner = heading ? { ...ctx, inHeading: true } : ctx
  const Tag = (level ? `h${level}` : 'div') as 'div'
  let o = 0
  const runs: ReactNode[] = []
  p.runs.forEach((x, i) => {
    const n = x.t === 'text' ? x.text.length : 1
    const a = Math.max(from, o)
    const b = Math.min(to ?? Infinity, o + n)
    if (b > a || (n === 0 && first && last)) {
      // (a tracked change keeps its author's color)
      const pieces = code && x.t === 'text' && !x.tc ? codePieces(code, a, b) : undefined
      const shown = x.t === 'text' && (a > o || b < o + n) ? { ...x, text: x.text.slice(a - o, b - o) } : x
      const parts = shown.t === 'text' && !pieces ? tabbedParts(shown.text, p, tabs) : []
      const box = boxOf(x) && boxSides(p.runs, i)
      if (parts.length < 2) runs.push(<InlineView key={i} x={shown} ctx={inner} o={a} pieces={pieces} tabs={tabs} box={box} exact={exact} />)
      else {
        // (one link around them, not one each)
        const href = shown.t === 'text' ? shown.href : undefined
        let at = a
        const views = parts.map((text, k) => {
          // (one box around them)
          const sides = box === undefined ? undefined : `${k || box.includes('l') ? 'l' : ''}${k < parts.length - 1 || box.includes('r') ? 'r' : ''}`
          const view = <InlineView key={k ? `${i}:${k}` : i} x={{ ...shown, text, href: undefined } as Inline} ctx={inner} o={at} tabs box={sides} exact={exact} />
          at += text.length
          return view
        })
        if (href) runs.push(<Fragment key={i}>{linked(inner, href, views)}</Fragment>)
        else runs.push(...views)
      }
    }
    o += n
  })
  return (
    <Tag
      dir={p.ps.bidi ? 'rtl' : undefined}
      role={role}
      aria-level={role ? (item?.[0] ?? heading) : undefined}
      aria-posinset={role && item ? item[1] : undefined}
      aria-setsize={role && item ? item[2] : undefined}
      data-li={ctx.web && item ? `${item[0]} ${listItem(p)?.bullet ? 'ul' : 'ol'}` : undefined}
      className={`${p.code !== undefined ? 'de-p de-code' : 'de-p'}${!last && p.ps.align === 'justify' ? ' de-just' : ''}${boxed !== undefined ? ' de-boxed' : ''}${gone ? ' de-gone' : ''}`}
      data-boxed={boxed || undefined}
      data-strut={low ? '' : undefined}
      data-least={p.ps.line && p.ps.lineRule === 'atLeast' ? '' : undefined}
      style={style}
      data-pa={pa}
      data-at={pa === undefined && !ctx.measuring ? drawnKey(p) : undefined}
      data-from={first ? undefined : from}
      data-to={to}
      data-end={end?.k}
      title={end ? tcTitle(ctx, end, false) : undefined}
      data-tabs={tabs ? tabsAttr(p.ps.tabs) : undefined}
      data-code={p.code}
      spellCheck={p.code !== undefined ? false : undefined}
      contentEditable={ctx.editable && !editable ? false : undefined}
    >
      {first && p.marker && (
        <MarkerView m={p.marker} ps={p.ps} editable={ctx.editable} exact={exact} usual={ctx.sz} />
      )}
      {outlined && p.bm?.map((name) => (inBoxes?.has(name) ? null : <a key={name} id={name} />))}
      {runs}
      {!visible &&
        (editable ? (
          <span data-o={0} data-empty="">
            {'\u200B'}
          </span>
        ) : (
          '\u200B'
        ))}
      {last && endsInBreak(p) && (
        <span data-o={o} data-empty="" style={{ ...(exact ? EXACT : {}), fontSize: pt(p.markSz) ?? (exact ? EXACT.fontSize : undefined), fontFamily: p.markFont ?? (exact ? EXACT.fontFamily : undefined) }}>
          {'\u200B'}
        </span>
      )}
    </Tag>
  )
}

const grids = new WeakMap<Table, ReturnType<typeof gridOf>>()
const gridCached = (t: Table) => {
  let g = grids.get(t)
  if (!g) grids.set(t, (g = gridOf(t)))
  return g
}
const gridRows = new WeakMap<Table, GridCell[][]>()
/** the cells of each row with their grid column */
const gridRowsOf = (t: Table) => {
  let r = gridRows.get(t)
  if (!r) {
    const rows: GridCell[][] = t.rows.map(() => [])
    for (const c of gridCached(t).cells) rows[c.ri].push(c)
    gridRows.set(t, (r = rows))
  }
  return r
}

const gapRows = new WeakMap<Table, Gap[][]>()
const gapsCached = (t: Table) => {
  let g = gapRows.get(t)
  if (!g) gapRows.set(t, (g = gapsOf(t)))
  return g
}

/** the width of a line of a cell, pt */
const lineW = (css: string | undefined) => (css && css !== 'none' ? parseFloat(css) || 0 : 0)

/** the lines across a cell, over its fill: each a thin band of a gradient from corner to corner */
function crossed(c: TableCell): string | undefined {
  const band = (line: string | undefined, to: string) => {
    const m = /^([\d.]+)pt\s+\w+\s+(\S+)/.exec(line ?? '')
    if (!m) return []
    // (at least a pixel wide with soft edges: thinner, it is drawn as a row of dashes)
    const half = `max(${Number(m[1]) / 2}pt, 0.5px)`
    return [`linear-gradient(to ${to}, transparent calc(50% - ${half} - 0.5px), ${m[2]} calc(50% - ${half} + 0.5px), ${m[2]} calc(50% + ${half} - 0.5px), transparent calc(50% + ${half} + 0.5px)) no-repeat`]
  }
  // (a gradient's lines of one color lie across its direction)
  const bands = [...band(c.cross?.down, 'top right'), ...band(c.cross?.up, 'bottom right')]
  return bands.length ? bands.join(', ') : undefined
}

/**
 * A table, or the rows [from, to) of one split across pages. A part after the first starts with copies of the header
 * rows (`head`): display only, not editable, not addressed. A merged cell cut by the page end is cut too: its content
 * stays on the page it starts on, an empty cell of the same look goes on below.
 */
function TableView({ t, ctx, pa, from = 0, to, head = 0, fromRow, toRow, units }: { t: Table; ctx: RenderCtx; pa?: string; from?: number; to?: number; head?: number } & RowParts) {
  // (all of it was taken out by accepting or rejecting changes: see `Editor.settle`)
  if (!t.rows.length) return null
  const { fit } = t
  const total = fit ? 1 : t.cols.reduce((a, b) => a + b, 0)
  /** a width of the columns in CSS: those of `fit` are shares of the table's */
  const css = (w: number) => (fit ? `${+(w * 100).toFixed(3)}%` : `${w}pt`)
  const shown = fit?.cols ?? t.cols
  /** cells that stand apart: the columns of the grid hold the room around them, half of it on each side but at the table's edge */
  const gap = t.look?.gap ?? 0
  const colW = (w: number, i: number) => (fit || !gap ? css(w) : css(Math.max(0, w - gap - (i ? 0 : gap / 2) - (i < shown.length - 1 ? 0 : gap / 2))))
  const frame = tableFrame(t)
  const style: CSSProperties = {
    ...(gap ? { borderCollapse: 'separate', borderSpacing: `${gap}pt`, borderTop: frame?.t, borderRight: frame?.r, borderBottom: frame?.b, borderLeft: frame?.l } : {}),
     width: fit?.pt ? `${fit.pt}pt` : fit?.pct ? `${+(fit.pct * 100).toFixed(3)}%` : total ? `${total}pt` : '100%' }
  const side = tableSide(t)
  if (side === 'center') style.margin = '0 auto'
  // (a right-to-left table wider than the text goes out at the left, as one from the left does at the right)
  else if (t.bidi && side === 'right') style.marginLeft = `calc(100% - ${style.width} - ${t.align ? 0 : (t.indL ?? 0)}pt)`
  else if (side === 'right') style.marginLeft = 'auto'
  else if (t.indL && !t.align) style.marginLeft = `${t.indL}pt`
  const end = Math.min(to ?? t.rows.length, t.rows.length)
  const cut = from > 0 || end < t.rows.length || !!fromRow || !!toRow
  // (not where rows are measured: they are read as they are drawn)
  if (gap && cut && !ctx.measuring) {
    const trim = spacingTrim((gap * 4) / 3, from, end, t.rows.length, from > 0 && head > 0, fromRow, toRow)
    if (trim.top) style.marginTop = -trim.top
    if (trim.bottom) style.marginBottom = -trim.bottom
  }
  /**
   * What a cell of a row cut by a page shows here: its blocks from the break the row goes on from (`start`) down to the
   * one it ends at here (`end`), the paragraph cut as one of the body is
   */
  const cellBlocks = (c: TableCell, ri: number, ci: number, start: Cur | undefined, stop: Cur | undefined, copy: boolean) => {
    const blocks = shownIn(t.rows, ri, c)
    const found = units?.[ri]?.cells[ci]
    const places = listPlaces(blocks)
    const out: ReactNode[] = []
    for (let i = start?.b ?? 0; i < blocks.length && (!stop || i < stop.b || (i === stop.b && stop.l > (start?.b === i ? start.l : 0))); i++) {
      const b = blocks[i]
      const lines = found?.blocks[i]
      const a = start?.b === i ? start.l : 0
      const z = stop?.b === i ? stop.l : 0
      let part: { from?: number; to?: number; height?: number } = {}
      if (b.t === 'tbl') part = { from: a || undefined, to: z || undefined }
      else if (lines && (a || z)) {
        const first = a ? lines.at?.[a] : 0
        const last = z ? lines.at?.[z] : undefined
        const height = z ? lines.ys[z] - (a ? lines.ys[a] : lines.top) : undefined
        // (where its lines start is being read, before this is painted: the place is kept)
        if (first === undefined || (z && last === undefined)) {
          out.push(<div key={`${i}:wait:${a}:${z}`} style={{ height: height ?? lines.bottom - lines.ys[a] }} />)
          continue
        }
        part = { from: first || undefined, to: last, height }
      }
      out.push(
        <BlockView
          key={b.t === 'p' ? `${i}:${b.ver ?? 0}:${part.from ?? ''}:${part.to ?? ''}` : `${i}:${part.from ?? ''}:${part.to ?? ''}`}
          block={b}
          // (what the copy shows is no second heading, list item or bookmark)
          ctx={copy ? { ...ctx, cell: true, repeat: true } : { ...ctx, cell: true }}
          pa={!copy && pa !== undefined && b.t === 'p' && b.pid !== undefined && !b.ro ? `${pa}.${ri}.${ci}.${i}` : undefined}
          {...spaceAround(b, beside(blocks, i, -1), beside(blocks, i, 1), ctx.addSpace, true)}
          frame={frameOf(blocks, i)}
          gone={gone(blocks, i)}
          place={placeOf(places, b)}
          nested
          {...part}
        />,
      )
    }
    return out
  }
  // (a continued merged cell is keyed by its grid column: two of them in one row may come from the same cell index of different rows)
  const heads = headerRows(t.rows)
  const cellView = (c: TableCell, ri: number, ci: number, rowSpan: number, copy: boolean, rest = false, gcol = ci) => {
    const under = t.rows.slice(ri, ri + rowSpan)
    // (a hidden row is not one the cell goes over)
    if (rowSpan > 1) rowSpan = Math.max(1, shownRows(t, ri, ri + rowSpan))
    /** the height a row of exact height leaves the content: what is over it is cut */
    const exact = under.length && under.every((r) => r.exact && r.h) ? under.reduce((a, r) => a + r.h!, 0) + gap * (under.length - 1) - c.pad[0] - c.pad[2] - (lineW(c.borders.t) + lineW(c.borders.b)) / (gap ? 1 : 2) : undefined
    const start = !copy && !rest && ri === from ? fromRow?.cur[ci] : undefined
    const stop = !copy && !rest && ri === end - 1 ? toRow?.cur[ci] : undefined
    const shown = rest ? [] : cellBlocks(c, ri, ci, start, stop, copy)
    // (what goes on stands at the top of its part, and so does what is cut off here)
    const goesOn = !!start && (start.b > 0 || start.l > 0)
    const lines = [tint(c.tc ?? t.rows[ri].tc), crossed(c)].filter(Boolean).join(', ')
    const look = shownCell(t, c)
    return (
    <td
      data-tc={c.tc?.k}
      title={c.tc ? tcTitle(ctx, c.tc, true) : undefined}
      role={ri < heads && !rest ? 'columnheader' : undefined}
      key={rest ? `m${gcol}` : ci}
      data-ci={rest ? undefined : ci}
      colSpan={c.colSpan > 1 ? c.colSpan : undefined}
      rowSpan={rowSpan > 1 ? rowSpan : undefined}
      contentEditable={(rest || (goesOn && !shown.length)) && ctx.editable ? false : undefined}
      style={{
        // (the columns go from the right by `dir` of the table; what is in a cell says its own direction)
        direction: t.bidi ? 'ltr' : undefined,
        borderTop: look.borders.t,
        borderRight: look.borders.r,
        borderBottom: look.borders.b,
        borderLeft: look.borders.l,
        background: lines ? [lines, cssColor(c.shd)].filter(Boolean).join(' ') : cssColor(c.shd),
        ...inkOver(c.shd),
        verticalAlign: goesOn || (stop && stop.b < c.blocks.length) ? 'top' : c.vAlign,
        // (what the height of turned text, all of the cell's, is a share of)
        height: c.turn && exact === undefined ? 1 : undefined,
        padding: `${goesOn ? 0 : look.pad[0]}pt ${look.pad[1]}pt ${look.pad[2]}pt ${look.pad[3]}pt`,
      }}
    >
      {!rest && (c.turn || exact !== undefined) ? (
        <div className={c.turn ? `de-turn de-turn-${c.turn}` : 'de-cut'} data-va={c.turn && c.vAlign} style={exact === undefined ? undefined : { [c.turn ? 'height' : 'maxHeight']: `${Math.max(0, exact)}pt` }}>
          {shown}
        </div>
      ) : (
        shown
      )}
    </td>
    )
  }
  const gaps = gapsCached(t)
  /** the columns a row leaves out before its first cell: a place without borders */
  const gapView = ([g, n]: Gap) => <td key={`before${g}`} className="de-gap" colSpan={n > 1 ? n : undefined} contentEditable={ctx.editable ? false : undefined} />
  /** row `ri`, its merged cells cut at row `limit` */
  const rowView = (ri: number, limit: number, copy: boolean) => {
    if (ctx.web && goneRow(t, ri)) return null
    const row = t.rows[ri]
    let cells: ReactNode[]
    if (!cut) {
      cells = row.cells.map((c, ci) => cellView(c, ri, ci, c.rowSpan, false))
      cells.unshift(...gaps[ri].map(gapView))
    }
    else {
      const at: { g: number; node: ReactNode }[] = []
      for (const gc of gridRowsOf(t)[ri]) at.push({ g: gc.g, node: cellView(gc.cell, ri, gc.ci, Math.min(gc.cell.rowSpan, limit - ri), copy) })
      // merged cells from the page before go on here, empty
      if (!copy && ri === from)
        for (const gc of gridCached(t).cells) if (gc.ri < from && gc.ri + gc.cell.rowSpan > from) at.push({ g: gc.g, node: cellView(gc.cell, ri, gc.ci, Math.min(gc.ri + gc.cell.rowSpan, limit) - ri, false, true, gc.g) })
      for (const x of gaps[ri]) at.push({ g: x[0], node: gapView(x) })
      cells = at.sort((a, b) => a.g - b.g).map((x) => x.node)
    }
    // (a part of a row that a page cuts is as high as the part is)
    const part = copy ? undefined : ri === end - 1 && toRow ? toRow.h : ri === from && fromRow ? fromRow.rest : undefined
    return (
      // (a header row shown again above a part is read there too: that part is a table of its own, which would have no
      // header without it, and the page the rows stand on may not be drawn)
      <tr key={copy ? `h${ri}` : ri} data-tr={!copy && pa !== undefined ? `${pa}.${ri}` : undefined} data-tc={row.tc?.k} title={row.tc ? tcTitle(ctx, row.tc, true) : undefined} className={[copy && 'de-head-copy', goneRow(t, ri) && 'de-gone'].filter(Boolean).join(' ') || undefined} contentEditable={copy && ctx.editable ? false : undefined} hidden={isHidden(row) || undefined} style={{ height: part !== undefined ? `${part}px` : row.h ? `${row.h}pt` : undefined }}>
        {cells}
      </tr>
    )
  }
  const resize = ctx.colResize && pa !== undefined && !pa.includes('.') && total > 0 ? ctx.colResize : undefined
  const drag = (i: number) => (e: RPointerEvent<HTMLDivElement>) => {
    const tbl = (e.currentTarget.parentElement as HTMLElement).querySelector('table')
    if (!tbl || !resize) return
    e.preventDefault()
    e.stopPropagation()
    // (the widths of `fit`, in points of the page: its width there is not that on the screen, which is zoomed)
    const wide = fit ? parseFloat(getComputedStyle(tbl).width) * 0.75 : total
    const from = fit ? columnWidths(t, wide / (fit.pct ?? 1)) : t.cols
    const ptPerPx = wide / tbl.getBoundingClientRect().width
    const x0 = e.clientX
    const handle = e.currentTarget
    handle.setPointerCapture(e.pointerId)
    const widths = (dx: number) => {
      const cols = [...from]
      // (a column of a right-to-left table is made wider by dragging its edge to the left)
      const d = dx * ptPerPx * (t.bidi ? -1 : 1)
      if (i < cols.length - 1) {
        const room = Math.max(-(cols[i] - 12), Math.min(d, cols[i + 1] - 12))
        cols[i] += room
        cols[i + 1] -= room
      } else cols[i] = Math.max(12, cols[i] + d)
      return cols
    }
    const move = (ev: PointerEvent) => {
      const cols = widths(ev.clientX - x0)
      tbl.querySelectorAll('col').forEach((c, k) => ((c as HTMLElement).style.width = gap && !fit ? colW(cols[k], k) : `${cols[k]}pt`))
      tbl.style.width = `${cols.reduce((a, b) => a + b, 0)}pt`
    }
    const up = (ev: PointerEvent) => {
      handle.removeEventListener('pointermove', move)
      handle.removeEventListener('pointerup', up)
      if (Math.abs(ev.clientX - x0) > 1) resize(Number(pa), widths(ev.clientX - x0))
    }
    handle.addEventListener('pointermove', move)
    handle.addEventListener('pointerup', up)
  }
  let edge = 0
  const handles = resize
    ? shown.map((w, i) => {
        edge += w
        return <div key={i} className="de-col-resize" contentEditable={false} style={{ [t.bidi ? 'right' : 'left']: `calc(${css(edge)} - 3px)` }} onPointerDown={drag(i)} />
      })
    : null
  const table = (
    // (with handles it is in a box as wide as it: a share of the text is that box's)
    <table className="de-tbl" aria-label={t.alt} dir={t.bidi ? 'rtl' : undefined} style={handles && fit?.pct ? { ...style, width: '100%' } : style}>
      {total > 0 && (
        <colgroup>
          {shown.map((w, i) => (
            <col key={i} style={{ width: colW(w, i) }} />
          ))}
        </colgroup>
      )}
      <tbody>
        {from > 0 && Array.from({ length: Math.min(head, from) }, (_, ri) => rowView(ri, head, true))}
        {Array.from({ length: end - from }, (_, k) => rowView(from + k, end, false))}
      </tbody>
    </table>
  )
  if (!handles) return table
  const off = style.marginLeft && style.marginLeft !== 'auto' ? style.marginLeft : undefined
  return (
    <div className="de-tbl-wrap" style={{ marginLeft: off, width: style.width, direction: t.bidi ? 'rtl' : undefined, marginRight: side === 'center' ? 'auto' : undefined, ...(side === 'center' || (side === 'right' && !t.bidi) ? { marginLeft: 'auto' } : {}) }}>
      {table}
      {handles}
    </div>
  )
}

/** a table part that begins or ends inside a row: the breaks, and where the rows can be cut */
interface RowParts {
  fromRow?: RowBreak
  toRow?: RowBreak
  units?: (RowUnits | undefined)[]
}

export interface BlockViewProps extends RowParts {
  block: Block
  ctx: RenderCtx
  /** editable address (top-level: block index; table: block index used as prefix) */
  pa?: string
  above?: number
  below?: number
  /** how it stands in the box of its borders (see `frameOf`) */
  frame?: string
  nested?: boolean
  /**
   * A part of a block split across pages: the characters [from, to) of a paragraph, the rows [from, to) of a table;
   * to undefined: to its end
   */
  from?: number
  to?: number
  /** a table part after the first: its header rows shown again above it */
  head?: number
  /** a paragraph part before the last: its height (px) */
  height?: number
  /** it takes no place (`gone`); by itself, whether it is a paragraph hidden whole */
  gone?: boolean
  /** a list item: its level, position and set size (`placeOf`): a string, so that an unchanged one is not drawn again */
  place?: string
}

export const placeOf = (places: Map<ListMarker, ListPlace> | undefined, b: Block): string | undefined => {
  const at = b.t === 'p' && b.marker ? places?.get(b.marker) : undefined
  return at && `${at.level} ${at.pos} ${at.size}`
}

export const BlockView = memo(function BlockView({ block, ctx, pa, above, below, frame = '', nested, from, to, head, height, gone, place, fromRow, toRow, units }: BlockViewProps) {
  // (a web page has nothing of what is hidden whole, but the places links go to)
  if (ctx.web && (gone ?? goneBlock(block))) return <>{[...namesIn([block])].map((name) => <a key={name} id={name} />)}</>
  switch (block.t) {
    case 'p':
      return <ParaView p={block} ctx={ctx} pa={pa} space={{ above, below }} frame={frame} from={from} to={to} height={height} gone={gone} place={place} />
    case 'tbl':
      return (
        <div className={goneBlock(block) ? 'de-gone' : undefined} style={{ overflow: 'visible' }} contentEditable={ctx.editable && (nested || pa === undefined) ? false : undefined}>
          <TableView t={block} ctx={ctx} pa={nested ? undefined : pa} from={from} to={to} head={head} fromRow={fromRow} toRow={toRow} units={units} />
        </div>
      )
    default:
      return <div />
  }
})

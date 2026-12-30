import { memo, useEffect, useId, useMemo, useRef, useState, type CSSProperties, type MouseEvent as ReactMouseEvent, type ReactNode } from 'react'
import { cssColor, cssPaint } from '../../core/color'
import { compoundLines, isCompound, pathData } from '../../core/pptx/lines'
import type { Bullet, Effects, Box, ClickAction, Fill, Shadow, SlideEl, SlideModel, Stroke, SlideTabStop, TCell, TextBody, Tiling, TPara, TRun } from '../../core/pptx/types'
import { ALIGN, tileSize } from '../../core/pptx/picfill'
import { frameOfText, type Margins } from '../../core/pptx/textframe'
import { underlineOf } from '../../core/pptx/underline'
import { parsePath } from '../../core/draw/path'
import { symbolShown, symbolTyped } from '../../core/symbol'
import { openHref } from '../../core/url'
import type { DocumentClient } from '../../core/worker/client'
import type { Framing } from '../common/copied-pictures'
import { chartUrl } from '../common/chart'
import { useIsoLayoutEffect, useMediaUrl } from '../common/hooks'
import { mathEl } from '../common/math'
import { layoutParas, tabPieces, tabsAttr } from '../docx/tabs'
import { langOf, useStrings } from '../strings'
import { LINE_GEOMS, lineEnds, pictureOutline, shapeParts } from '../../core/pptx/geometry'
import { fitDiagram, gradStops, LUMA, pathFill, patternMix, pictureSteps, rectGradientSvg } from '../../core/pptx/paint'
import { patternSvg } from '../../core/pattern'
import { usePaintedUrl } from './painted'
import { getSel } from '../edit/input'
import { photoTurn } from '../edit/picture'
import { sizeObserver } from '../common/dom'

/**
 * A click on a field or an equation (one thing, not editable) puts the caret beside it, on the side clicked: inside it
 * nothing typed would reach the text.
 */
export function caretBeside(atom: Element, x: number) {
  const s = getSel(atom)
  // (a drag across it is left as it is)
  if (!s?.isCollapsed) return
  const box = atom.getBoundingClientRect()
  const at = Array.prototype.indexOf.call(atom.parentNode!.childNodes, atom)
  s.collapse(atom.parentNode, x > box.left + box.width / 2 ? at + 1 : at)
}

function boxStyle(b: Box): CSSProperties {
  const t: string[] = []
  if (b.rot) t.push(`rotate(${b.rot}deg)`)
  return { left: b.x, top: b.y, width: b.w, height: b.h, transform: t.length ? t.join(' ') : undefined }
}

/**
 * A stretched picture where `stretched` puts it. A CSS position in percent puts that point of the picture on the same
 * point of the box, so the offset is divided by the room between the two; a picture as wide as the box and moved has
 * none, and is made a hair narrower.
 */
function placed(at: [number, number, number, number] | undefined): CSSProperties {
  if (!at) return { backgroundSize: '100% 100%', backgroundRepeat: 'no-repeat' }
  const [x, y, w, h] = at
  const side = (from: number, size: number) => {
    const s = Math.abs(1 - size) < 1e-4 && Math.abs(from) > 1e-6 ? 1 - 1e-4 : size
    return { size: `${s * 100}%`, at: s === 1 ? '0%' : `${(from / (1 - s)) * 100}%` }
  }
  const across = side(x, w)
  const down = side(y, h)
  return { backgroundSize: `${across.size} ${down.size}`, backgroundPosition: `${across.at} ${down.at}`, backgroundRepeat: 'no-repeat' }
}

/** tiles of the size `tileSize` says, from the corner `algn` names moved by the offset (mirrored tiles are not) */
function tiled(t: Tiling | undefined, size: [number, number] | null | undefined): CSSProperties {
  const [ax, ay] = ALIGN[t?.algn ?? 'tl'] ?? [0, 0]
  return {
    backgroundSize: size ? `${size[0]}px ${size[1]}px` : 'auto',
    backgroundPosition: `calc(${ax * 100}% + ${t?.tx ?? 0}px) calc(${ay * 100}% + ${t?.ty ?? 0}px)`,
    backgroundRepeat: 'repeat',
  }
}

/**
 * A fill as CSS. `background` loads what a url() in it names, so a color or gradient of the model (read from the
 * file, or sent by a peer) is only used when it is exactly that: see `cssColor`.
 */
function fillCss(fill: Fill | undefined, url: string | null | undefined, tile?: [number, number] | null): CSSProperties | undefined {
  if (!fill) return undefined
  switch (fill.t) {
    case 'solid': {
      const c = cssColor(fill.c)
      if (!c) return undefined
      if (!fill.patt) return { background: c }
      const bg = cssColor(fill.patt.bg)
      if (!bg) return { background: c }
      return {
        // (the two colors mixed, under the tiles: what shows where a host's content policy lets no data: picture in)
        ...(opaque(c) && opaque(bg) ? { backgroundColor: patternMix(c, bg, fill.patt.prst) } : {}),
        backgroundImage: `url("data:image/svg+xml,${encodeURIComponent(patternSvg(fill.patt.prst, c, bg))}")`,
        backgroundSize: '8px 8px',
        backgroundRepeat: 'repeat',
      }
    }
    case 'grad': {
      const css = cssPaint(fill.css)
      if (!css) return undefined
      const stops = fill.rect && gradStops(css)
      if (!stops?.length) return { background: css }
      // along the sides: a picture of its own over the box, with the round one under it where a host's content policy
      // lets no data: picture in (not under colors it would show through)
      const sides = `url("data:image/svg+xml,${encodeURIComponent(rectGradientSvg(stops, fill.rect!))}")`
      return { backgroundImage: stops.every((s) => s.color.a >= 1) ? `${sides}, ${css}` : sides, backgroundSize: '100% 100%', backgroundRepeat: 'no-repeat' }
    }
    case 'img':
      return url && url !== 'unsupported' ? { backgroundImage: `url("${url}")`, ...(fill.tile ? tiled(fill.tiling, tile) : placed(fill.at)) } : undefined
    default:
      return undefined
  }
}

/**
 * The address of the picture a fill shows, its effects (transparency, recoloring) worked into its pixels: what is drawn
 * over it is not to take them. `painting`: that is still being done, and nothing of the picture is shown meanwhile.
 */
function useFillUrl(client: DocumentClient, fill: Fill | undefined, enabled: boolean) {
  const file = useMediaUrl(client, fill?.t === 'img' ? fill.target : undefined, enabled)
  const url = usePaintedUrl(file, fill?.t === 'img' ? fill.fx : undefined, true)
  return { url, painting: (!!file && !url) || undefined, tile: useTileSize(client, fill, enabled) }
}

/** the size of a tile of a tiled fill, read from the picture's own bytes (its resolution says how large it is) */
function useTileSize(client: DocumentClient, fill: Fill | undefined, enabled: boolean): [number, number] | null {
  const tiled = enabled && fill?.t === 'img' && fill.tile ? fill : undefined
  const key = tiled ? `${tiled.target}\n${tiled.tiling?.sx}\n${tiled.tiling?.sy}` : ''
  const [done, setDone] = useState<{ key: string; size: [number, number] | null }>()
  useEffect(() => {
    if (!tiled) return
    let live = true
    void (client.call('part', tiled.target) as Promise<Blob>)
      .then(async (blob) => live && setDone({ key, size: tileSize(new Uint8Array(await blob.arrayBuffer()), tiled.tiling) }))
      .catch(() => {})
    return () => {
      live = false
    }
  }, [client, key])
  return done && done.key === key ? done.size : null
}

/** an underline that CSS cannot put on the same element as a line through: the line through goes inside */
const struckApart = (r: TRun) => !!(r.strike && r.u && (r.uColor || (r.uStyle && underlineOf(r.uStyle).style !== 'solid')))

function runStyle(r: TRun): CSSProperties {
  const s: CSSProperties = { fontSize: `${r.baseline ? r.sz * 0.65 : r.sz}pt` }
  if (r.b) s.fontWeight = 700
  if (r.i) s.fontStyle = 'italic'
  const deco = [r.u ? 'underline' : '', r.strike && !struckApart(r) ? 'line-through' : ''].filter(Boolean).join(' ')
  if (deco) s.textDecoration = deco
  if (r.u && r.uStyle) {
    const { style, heavy } = underlineOf(r.uStyle)
    if (style !== 'solid') s.textDecorationStyle = style
    if (heavy) s.textDecorationThickness = '0.12em'
  }
  if (r.spc) s.letterSpacing = `${r.spc}pt`
  if (r.smallCaps) s.fontVariantCaps = 'small-caps'
  if (r.color) s.color = cssColor(r.color)
  // (a symbol font after the text's own, for the pictures that have no Unicode character; in the editor and in a
  // picture of the slide alike)
  if (r.font || r.sym) s.fontFamily = [r.font ?? (r.sym && 'Calibri'), r.sym && `"${r.sym}"`].filter(Boolean).join(', ')
  if (r.baseline) s.verticalAlign = r.baseline > 0 ? 'super' : 'sub'
  if (r.caps) s.textTransform = 'uppercase'
  const hl = cssColor(r.hl)
  if (r.u && r.uColor) s.textDecorationColor = cssColor(r.uColor)
  // (the outline over the fill, as PowerPoint draws it)
  const line = r.line && cssColor(r.line.c)
  if (line) s.WebkitTextStroke = `${+r.line!.w}px ${line}`
  // (the color stays the text's, for the underline and the caret: the fill of the characters alone goes)
  const grad = r.grad ? cssPaint(r.grad) : undefined
  if (grad || r.hollow) s.WebkitTextFillColor = 'transparent'
  if (grad) {
    // the gradient shows through the letters, each line's part of the run with the whole of it (as in a PDF)
    s.backgroundImage = hl ? `${grad}, linear-gradient(${hl}, ${hl})` : grad
    s.backgroundClip = s.WebkitBackgroundClip = hl ? 'text, border-box' : 'text'
    s.boxDecorationBreak = s.WebkitBoxDecorationBreak = 'clone'
  } else if (hl) s.background = hl
  return s
}

/** what a slide show reads off the element clicked; an address only as `openHref` lets it through */
function actionData({ href, jump, show }: ClickAction) {
  const url = openHref(href)
  if (show === undefined && jump === undefined && !url) return undefined
  return { 'data-act': '', 'data-show': show, 'data-jump': show === undefined ? jump : undefined, 'data-href': url }
}

export interface TextEdit {
  /** contentEditable root callback */
  root: (el: HTMLDivElement | null) => void
}

/** what a run draws: its equation typeset (`alone` in its paragraph: on a line of its own), else its text */
function runContent(r: TRun, tabbed: boolean, alone: boolean): ReactNode {
  if (r.math) return mathEl(alone && r.math.a?.displaystyle ? { ...r.math, a: { ...r.math.a, display: 'block' } } : r.math)
  const text = r.sym ? symbolShown(r.symText ? symbolTyped(r.text, r.sym) : r.text, r.sym) : r.text
  const out = tabbed ? tabPieces(text) : text
  return struckApart(r) ? <span style={{ textDecoration: 'line-through' }}>{out}</span> : out
}

/** tabs of one text laid out to their stops: of more, the rest are left to the browser (each costs a layout) */
const MAX_LAID_TABS = 1000

/** the paragraphs of `text` whose tabs are laid out: those that have one, up to `MAX_LAID_TABS` tabs together */
function tabbedParas(text: TextBody): Set<TPara> {
  const out = new Set<TPara>()
  // (vertical text keeps the browser's tabs: the layout goes across)
  if (text.vert) return out
  let left = MAX_LAID_TABS
  for (const p of text.paras) {
    let n = 0
    for (const r of p.runs) for (let i = r.text.indexOf('\t'); i >= 0 && n <= left; i = r.text.indexOf('\t', i + 1)) n++
    if (!n || n > left) continue
    left -= n
    out.add(p)
  }
  return out
}

/** lays out the tabs of `paras`, all read before any is written (one text after another would lay the page out once for each) */
function layUpright(paras: Iterable<HTMLElement>) {
  // (measured upright: the boxes of turned text are not those of its lines)
  const turned = new Map<HTMLElement, string>()
  for (const p of paras) for (let e = p.parentElement; e; e = e.parentElement) if (e.style.transform.includes('rotate')) turned.set(e, e.style.transform)
  for (const e of turned.keys()) e.style.transform = 'none'
  layoutParas(paras)
  for (const [e, t] of turned) e.style.transform = t
}

/**
 * A browser gives a block of columns of limited height more columns than asked for when the text is longer: beside the
 * box. Such a block is made as much higher as its text needs to fit in its own columns (as `columns` of the PDF does).
 */
function fitColumns(block: HTMLElement) {
  block.style.height = ''
  block.style.maxHeight = '100%'
  if (block.scrollWidth <= block.clientWidth + 1) return
  const room = block.clientHeight
  block.style.maxHeight = 'none'
  const width = (h: number) => ((block.style.height = `${h}px`), block.scrollWidth)
  // (with room to spare: what still runs over is a word wider than its column, which no height cures)
  const least = width(1e6)
  let lo = room
  let hi = Math.max(1, room) * 2
  while (hi < 1e6 && width(hi) > least + 1) (lo = hi), (hi *= 2)
  while (hi - lo > 1) {
    const mid = Math.ceil((lo + hi) / 2)
    if (mid >= hi) break
    if (width(mid) > least + 1) lo = mid
    else hi = mid
  }
  block.style.height = `${hi}px`
}

/**
 * Places the tabs of a slide's paragraphs at their stops: all of them when the slide is drawn, gets a size (a hidden one
 * has nothing to measure by) or a font has loaded; while a text is edited, those of that text alone, so that a key costs
 * nothing for the others.
 */
function useTabStops(model: SlideModel, edited: TextBody | undefined) {
  const root = useRef<HTMLDivElement>(null)
  useIsoLayoutEffect(() => {
    const el = root.current
    if (!el) return
    let laid = false
    const lay = () => {
      const paras = el.querySelectorAll<HTMLElement>('[data-tabs]')
      const cols = el.querySelectorAll<HTMLElement>('[data-cols]')
      laid = !(paras.length || cols.length) || el.getBoundingClientRect().width > 0
      if (laid && paras.length) layUpright(paras)
      if (laid) cols.forEach(fitColumns)
    }
    lay()
    const sized = sizeObserver(el, () => laid || lay())
    sized.observe(el)
    const fonts = el.ownerDocument.fonts
    fonts?.addEventListener('loadingdone', lay)
    return () => {
      sized.disconnect()
      fonts?.removeEventListener('loadingdone', lay)
    }
  }, [model])
  // the box being edited, and the one just left, which is drawn anew as well
  const was = useRef<Element | null>(null)
  useIsoLayoutEffect(() => {
    const el = root.current
    if (!el) return
    const now = edited ? el.querySelector('.de-txt-edit') : null
    const boxes = new Set([was.current, now])
    was.current = now
    const paras = Array.from(boxes).flatMap((b) => (b && el.contains(b) ? Array.from(b.querySelectorAll<HTMLElement>('[data-tabs]')) : []))
    const cols = Array.from(boxes).flatMap((b) => (b && el.contains(b) ? Array.from(b.querySelectorAll<HTMLElement>('[data-cols]')) : []))
    if (!(el.getBoundingClientRect().width > 0)) return
    if (paras.length) layUpright(paras)
    cols.forEach(fitColumns)
  }, [edited])
  return root
}

/** a picture bullet, as large as `draw/text.ts` sets it in a PDF; its `•` where the browser cannot show the picture */
function BulletPicture({ client, live, target, text }: { client: DocumentClient; live: boolean; target: string; text: string }) {
  const url = useMediaUrl(client, target, live)
  if (url === 'unsupported') return text
  return url ? <img src={url} data-oe-mark="" alt={text} style={{ display: 'inline-block', verticalAlign: 'baseline', height: '0.7em', maxWidth: '2.1em', objectFit: 'contain' }} /> : null
}

/** the look of a list's mark: as wide as the hanging indent at least */
const bulletStyle = (b: Bullet, hang: number): CSSProperties => ({ minWidth: hang || undefined, paddingInlineEnd: hang ? undefined : '0.4em', fontSize: `${b.sz}pt`, color: cssColor(b.color), fontFamily: b.font })

/**
 * A paragraph of the text being edited. Its bullet or number is drawn by CSS (`::before`), and is no part of the page:
 * an element before the text takes the caret (Home, a click on it, ← at the start), and what is typed there reaches
 * nothing; a copy takes its character along.
 */
function EditPara({ bullet, hang = 0, client, live = false, style, ...rest }: { bullet?: Bullet; hang?: number; client?: DocumentClient; live?: boolean; style: CSSProperties; children: ReactNode; 'data-pa'?: string; 'data-tabs'?: string }) {
  const picture = bullet?.img
  const url = useMediaUrl(client!, client ? picture : undefined, live)
  const shown = picture && url && url !== 'unsupported' ? url : undefined
  const vars: Record<string, string | number | undefined> = {}
  if (bullet) {
    const look = bulletStyle(bullet, hang)
    Object.assign(vars, { '--bul-w': hang ? `${hang}px` : undefined, '--bul-pr': look.paddingInlineEnd, '--bul-size': look.fontSize, '--bul-color': look.color, '--bul-font': look.fontFamily, '--bul-img': shown && `url("${shown}")` })
  }
  // (what a picture mark is said to be, as the picture of a slide that is not edited says it)
  if (bullet && shown) vars['--bul-alt'] = JSON.stringify(bullet.text)
  return <div {...rest} style={{ ...style, ...vars } as CSSProperties} data-bul={bullet ? (shown ? '' : bullet.text) : undefined} data-bul-img={shown ? '' : undefined} />
}

/** the text of each box of a slide that is shown, not edited: what a copy of it is read from (see viewCopy.ts) */
export const shownText = new WeakMap<Element, TextBody>()

const tabStopsAttr = (tabs: SlideTabStop[] | undefined) => tabsAttr(tabs?.map((t) => ({ pos: t.pos * 0.75, a: t.a })))

/** (drawn again only when its text is: a key typed in one box of a slide leaves the others as they are) */
export const TextView = memo(function TextView({ text, flow, edit, bare, upended, client, live = true, frame }: { text: TextBody; flow?: boolean; edit?: TextEdit; /** nothing is drawn around the text */ bare?: boolean; /** its shape is flipped vertically: PowerPoint turns the text round */ upended?: boolean; /** reads the pictures of picture bullets, once `live` */ client?: DocumentClient; live?: boolean; /** the margins of its shape's text rectangle */ frame?: Margins }) {
  const str = useStrings()
  const prompt = text.ph && { title: str.pptx.placeholderTitle, subtitle: str.pptx.placeholderSubtitle, text: str.pptx.placeholder }[text.ph]
  const tabbed = tabbedParas(text)
  const [l, t, r, b] = text.ins.map((v, i) => v + (frame?.[i] ?? 0))
  const style: CSSProperties = {
    ...(flow ? { position: 'relative', inset: 'auto', minHeight: '100%' } : {}),
    padding: `${t}px ${r}px ${b}px ${l}px`,
    justifyContent: text.anchor === 'ctr' ? 'center' : text.anchor === 'b' ? 'flex-end' : 'flex-start',
  }
  if (text.vert) style.writingMode = text.vert === 'vert270' ? 'sideways-lr' : 'vertical-rl'
  // (turned about the box's centre, the editor's caret and selection with it)
  const turn = (text.rot ?? 0) + (upended ? 180 : 0)
  if (turn % 360) style.transform = `rotate(${turn}deg)`
  // columns filled one after the other, as PowerPoint fills them. CSS columns are no flex box: they are in a block of
  // their own, no taller than the text box, which the box anchors as a whole (as the PDF does)
  const cols = text.cols && text.cols.n > 1 ? text.cols : undefined
  // (vertical text with columns is as it was, a block at the top: its columns run the other way, and "no taller than
  // the box" is not what bounds them)
  // (a block centred between the sides, `anchorCtr`, is one of its own too: as wide as its widest line)
  const centred = !!text.anchorCtr && !text.vert
  const anchored = (!!cols && !text.vert) || centred
  if (cols && !anchored) Object.assign(style, { display: 'block', columnCount: cols.n, columnGap: cols.spc, columnFill: 'auto' })
  const colsStyle: CSSProperties | undefined = anchored
    ? { ...(!text.wrap && !cols ? { display: 'flex', flexDirection: 'column' } : {}), ...(cols ? { columnCount: cols.n, columnGap: cols.spc, columnFill: 'auto', maxHeight: '100%', flexShrink: 0 } : {}), ...(centred ? { alignSelf: 'center', maxWidth: '100%', minWidth: '1em' } : {}), ...(edit ? { outline: 'none' } : {}) }
    : undefined
  // (a placeholder says what goes in it; a shape drawn by hand says nothing, and is framed where it could not be seen)
  if (text.empty && !edit) return <div className="de-txt" lang={prompt && langOf(str)} style={style} data-placeholder={prompt} data-frame={text.ph || bare ? '' : undefined} />
  const box = text.wrap ? 'de-txt' : 'de-txt de-nowrap'
  const body = (
    <div
      ref={edit?.root ?? ((el) => void (el && shownText.set(el, text)))}
      className={anchored ? undefined : box + (edit ? ' de-txt-edit' : '')}
      style={anchored ? colsStyle : style}
      data-placeholder={prompt}
      data-cols={anchored && cols ? '' : undefined}
      contentEditable={edit ? true : undefined}
      suppressContentEditableWarning
      spellCheck={edit ? false : undefined}
    >
      {text.paras.map((p, i) => {
        const ps: CSSProperties = {
          textAlign: p.algn,
          // (`marL` is from the side the paragraph begins at)
          direction: p.rtl ? 'rtl' : undefined,
          paddingLeft: (!p.rtl && p.marL) || undefined,
          paddingRight: (p.rtl && p.marL) || undefined,
          textIndent: p.indent || undefined,
          paddingTop: p.spcBef || undefined,
          paddingBottom: p.spcAft || undefined,
          lineHeight: p.lnPx ? `${p.lnPx}px` : p.lnPct ? +(p.lnPct * 1.2).toFixed(3) : 1.2,
          // (a tab without a stop set goes to the next default one: PowerPoint's is an inch)
          tabSize: `${p.tabDef ?? 96}px`,
        }
        // lines that do not wrap: a paragraph is as wide as its longest (at least the box's width), and a longer one runs
        // over the box on the sides its alignment gives (CSS aligns no line wider than its block)
        if (!text.wrap && !cols) Object.assign(ps, { inlineSize: 'max-content', minInlineSize: '100%', alignSelf: p.algn === 'center' ? 'center' : p.algn === 'right' ? 'flex-end' : 'flex-start' })
        const laid = tabbed.has(p)
        const alone = p.runs.length === 1
        if (!p.runs.length || p.runs.every((x) => !x.text && !x.br)) ps.fontSize = `${p.endSz}pt`
        const hang = p.indent < 0 ? -p.indent : 0
        let o = 0
        const nodes: ReactNode[] = p.runs.map((r, k) => {
          const at = o
          o += r.fld ? 1 : r.br ? 1 : r.text.length
          if (edit) {
            if (r.fld)
              return (
                <span key={k} data-o={at} data-obj="" contentEditable={false} style={runStyle(r)} onMouseUp={(e) => caretBeside(e.currentTarget, e.clientX)}>
                  {runContent(r, laid, alone)}
                </span>
              )
            return (
              <span key={k} data-o={at} style={runStyle(r)}>
                {r.br ? '\n' : runContent(r, laid, alone)}
              </span>
            )
          }
          const href = openHref(r.href)
          return r.br ? (
            <br key={k} data-r={k} />
          ) : href ? (
            <a key={k} data-r={k} href={href} target="_blank" rel="noreferrer noopener" style={{ color: 'inherit' }}>
              <span style={runStyle(r)}>{runContent(r, laid, alone)}</span>
            </a>
          ) : (
            // (a target that is not followed stays readable, as the address of a cell's link does)
            <span key={k} data-r={k} style={runStyle(r)} title={r.href} {...actionData({ jump: r.jump, show: r.show })}>
              {runContent(r, laid, alone)}
            </span>
          )
        })
        const empty = o === 0
        // (a paragraph that ends in a line break ends in an empty line, which the browser does not draw by itself; see
        // `endsInBreak` in docx/render.tsx)
        const end = [...p.runs].reverse().find((r) => r.fld || r.br || r.text)
        const broken = !!end && !end.fld && (end.br || end.text.endsWith('\n'))
        const bullet = !empty ? p.bullet : undefined
        const Para = edit ? EditPara : 'div'
        return (
          <Para key={`${i}:${p.ver ?? 0}`} style={ps} data-pa={edit ? String(i) : undefined} data-tabs={laid ? tabStopsAttr(p.tabs) : undefined} {...(edit ? { bullet, hang, client, live } : {})}>
            {bullet && !edit && (
              <span className="de-bul" style={bulletStyle(bullet, hang)}>
                {bullet.img && client ? <BulletPicture client={client} live={live} target={bullet.img} text={bullet.text} /> : bullet.text}
              </span>
            )}
            {nodes}
            {/* the caret and a composition in an empty paragraph have its text's color (not its font: that moves the line) */}
            {empty &&
              (edit ? (
                <span data-o={0} data-empty="" style={{ color: cssColor(p.end?.color) }}>
                  {'\u200B'}
                </span>
              ) : (
                '\u200B'
              ))}
            {broken && (
              <span data-o={edit ? o : undefined} data-empty={edit ? '' : undefined} style={{ fontSize: `${p.endSz}pt` }}>
                {'\u200B'}
              </span>
            )}
          </Para>
        )
      })}
    </div>
  )
  if (!anchored) return body
  // (the box being edited is the whole text box, as one without columns: its outline, and a click on the part of it
  // the text does not reach, which keeps the text being edited and puts the caret at the end of the text it is nearer)
  const onBlank = (e: ReactMouseEvent<HTMLDivElement>) => {
    const inner = e.currentTarget.firstElementChild as HTMLElement | null
    if (e.target !== e.currentTarget || !inner) return
    e.preventDefault()
    e.stopPropagation()
    const range = inner.ownerDocument.createRange()
    range.selectNodeContents(inner)
    range.collapse(e.clientY < inner.getBoundingClientRect().top)
    const sel = getSel(inner)
    sel?.removeAllRanges()
    sel?.addRange(range)
    inner.focus({ preventScroll: true })
  }
  return (
    <div className={box + (edit ? ' de-txt-edit' : '')} style={style} onMouseDown={edit ? onBlank : undefined}>
      {body}
    </div>
  )
})

const END_SIZE = { sm: 2, med: 3, lg: 5 }

/** a line end as PowerPoint draws it: its kind, 2, 3 or 5 times the line's width (at least 2 pt's) across and along */
function Marker({ id, s, end }: { id: string; s: Stroke; end: 'head' | 'tail' }) {
  const kind = end === 'head' ? s.head : s.tail
  const base = Math.max(s.w, 8 / 3) / Math.max(s.w, 0.01)
  const mw = base * END_SIZE[(end === 'head' ? s.headLen : s.tailLen) ?? 'med']
  const mh = base * END_SIZE[(end === 'head' ? s.headW : s.tailW) ?? 'med']
  const color = cssColor(s.c)
  const centred = kind === 'diamond' || kind === 'oval'
  return (
    <marker id={id} viewBox="0 0 10 10" refX={centred ? 5 : 10} refY="5" markerWidth={mw} markerHeight={mh} orient="auto-start-reverse" preserveAspectRatio="none" overflow="visible">
      {kind === 'oval' ? (
        <ellipse cx="5" cy="5" rx="5" ry="5" fill={color} />
      ) : kind === 'arrow' ? (
        <path d="M0 0 L10 5 L0 10" fill="none" stroke={color} strokeWidth={10 / mw} />
      ) : (
        <path d={kind === 'stealth' ? 'M0 0 L10 5 L0 10 L4 5 Z' : kind === 'diamond' ? 'M0 5 L5 0 L10 5 L5 10 Z' : 'M0 0 L10 5 L0 10 Z'} fill={color} />
      )}
    </marker>
  )
}

/** an outer shadow as CSS: of what the element draws (its transparent pixels cast none), turned with it */
function shadowCss(sh: Shadow | undefined): CSSProperties {
  const c = sh && cssColor(sh.c)
  return c ? { filter: `drop-shadow(${+sh.dx.toFixed(2)}px ${+sh.dy.toFixed(2)}px ${+(sh.blur / 2).toFixed(2)}px ${c})` } : {}
}

/** a color with no transparency (`rgba()`, `#rrggbbaa` and `transparent` are not) */
const opaque = (c: string | undefined) => !!c && (/^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/i.test(c) || /^rgb\(\s*[\d.]+%?(?:\s*,\s*|\s+)[\d.]+%?(?:\s*,\s*|\s+)[\d.]+%?\s*\)$/i.test(c) || (/^[a-z]+$/i.test(c) && c.toLowerCase() !== 'transparent'))

/**
 * What a shadowed shape casts, drawn with no filter where the shape is a plain box: a rectangle, rounded rectangle or
 * ellipse with an opaque fill (and, if any, an opaque solid line, which the shadow takes in as spread) has its own
 * outline for the shadow's, and `box-shadow` draws that without the layer of its own a filter makes (the page paints
 * every filtered element apart: slow on a slide of hundreds). Other shapes keep `shadowCss`.
 */
function boxShadow(el: Extract<SlideEl, { t: 'shape' }>): CSSProperties | undefined {
  const { shadow: sh, stroke: s, fill, box } = el
  const c = sh && cssColor(sh.c)
  if (!sh || !c || el.path || fill?.t !== 'solid' || fill.patt || !opaque(cssColor(fill.c))) return undefined
  if (s && (s.dash || !(s.w > 0) || !opaque(cssColor(s.c)))) return undefined
  const ss = Math.min(box.w, box.h)
  const r =
    el.geom === 'rect' || el.geom === 'flowChartProcess'
      ? 0
      : el.geom === 'ellipse'
        ? '50%'
        : el.geom === 'roundRect'
          ? Math.max(0, Math.min(ss * ((el.adj?.adj ?? 16667) / 100000), ss / 2))
          : undefined
  if (r === undefined) return undefined
  const f = (n: number) => +n.toFixed(2)
  // (a filter's blur is a standard deviation, a box-shadow's twice that)
  return { borderRadius: r, boxShadow: `${f(sh.dx)}px ${f(sh.dy)}px ${f(sh.blur)}px ${f((s?.w ?? 0) / 2)}px ${c}` }
}

export interface SlideEditing {
  sid: number
  /** [row, column]: the text is a cell's of table `sid` */
  cell?: [number, number]
  text: TextBody
  edit: TextEdit
}

/** path data quoted into a CSS value: numbers and commands, nothing that could end the quote */
const clipPathOf = (d: string | null) => (d !== null && /^[\sA-Za-z0-9.,+-]*$/.test(d) ? `path(evenodd, "${d}")` : undefined)

const flipCss = (b: Box) => (b.flipH || b.flipV ? `scale(${b.flipH ? -1 : 1}, ${b.flipV ? -1 : 1})` : undefined)
/** the same for a path of the box's own SVG */
const flipPath = (b: Box) => (b.flipH || b.flipV ? `translate(${b.flipH ? b.w : 0} ${b.flipV ? b.h : 0}) scale(${b.flipH ? -1 : 1} ${b.flipV ? -1 : 1})` : undefined)

/** the lines of a compound line along the path `d` */
function CompoundLine({ d, line, transform }: { d: string; line: Stroke; transform?: string }) {
  return compoundLines(parsePath(d), line.w, line.cmpd!).map((ln, i) => (
    <path key={i} d={pathData(ln.d)} transform={transform} fill="none" stroke={cssColor(line.c) ?? 'none'} strokeWidth={ln.w} strokeDasharray={line.dash} strokeLinejoin="miter" />
  ))
}

/** `Effects` as an SVG filter: of the outline alone, the text over it stays as it is */
function EffectsFilter({ id, fx, w, h }: { id: string; fx: Effects; w: number; h: number }) {
  const { glow, soft, inner } = fx
  // (room around the box for what goes out of it: the halo, and a line's half outside)
  const pad = (glow?.r ?? 0) * 2 + 32
  const body = inner ? 'shaded' : soft ? 'soft' : 'SourceGraphic'
  return (
    <svg width="0" height="0" aria-hidden style={{ position: 'absolute' }}>
      <filter id={id} filterUnits="userSpaceOnUse" x={-pad} y={-pad} width={w + 2 * pad} height={h + 2 * pad} colorInterpolationFilters="sRGB">
        {!!soft && (
          <>
            <feMorphology in="SourceAlpha" operator="erode" radius={soft / 2} />
            <feGaussianBlur stdDeviation={soft / 4} result="faded" />
            <feComposite in="SourceGraphic" in2="faded" operator="in" result="soft" />
          </>
        )}
        {inner && (
          <>
            {/* what is outside the outline, moved and blurred, seen only inside it */}
            <feFlood floodColor={cssColor(inner.c)} result="color" />
            <feComposite in="color" in2="SourceAlpha" operator="out" />
            <feOffset dx={inner.dx} dy={inner.dy} />
            <feGaussianBlur stdDeviation={inner.blur / 2} />
            <feComposite in2="SourceAlpha" operator="in" result="shade" />
            <feMerge result="shaded">
              <feMergeNode in={soft ? 'soft' : 'SourceGraphic'} />
              <feMergeNode in="shade" />
            </feMerge>
          </>
        )}
        {glow && (
          <>
            <feMorphology in="SourceAlpha" operator="dilate" radius={glow.r / 2} />
            <feGaussianBlur stdDeviation={glow.r / 4} result="grown" />
            <feFlood floodColor={cssColor(glow.c)} />
            <feComposite in2="grown" operator="in" result="halo" />
            <feMerge>
              <feMergeNode in="halo" />
              <feMergeNode in={body} />
            </feMerge>
          </>
        )}
      </filter>
    </svg>
  )
}

function ShapeView({ el, client, live, editing }: { el: Extract<SlideEl, { t: 'shape' }>; client: DocumentClient; live: boolean; editing?: SlideEditing }) {
  const id = useId().replace(/:/g, '')
  const { box, fill } = el
  const isLine = LINE_GEOMS.has(el.geom)
  const { url, painting, tile } = useFillUrl(client, fill, live)
  // (worked out from guides: not again while the shape is as it was, as when something else on its slide is dragged)
  const parts = useMemo(() => shapeParts(el, box.w, box.h), [el, box.w, box.h])
  const flip = flipPath(box)
  const isRect = !isLine && !el.path && (el.geom === 'rect' || el.geom === 'flowChartProcess')
  // one color is painted by the SVG (which can name a url() too); what is more than a color, by a box of CSS under it
  const plain = !isLine && fill?.t === 'solid' && !fill.patt
  const solid = plain ? cssColor(fill.c) : undefined
  const css = !isLine && !plain ? fillCss(fill, url, tile) : undefined
  const s = el.stroke
  const w = Math.max(box.w, 1)
  const h = Math.max(box.h, 1)
  const boxed = !isLine && !el.effects ? boxShadow(el) : undefined
  const lined = parts.filter((p) => p.stroke !== false)
  // A line, and an outlined shape with neither fill nor text, takes the pointer on what is drawn of it only: a click
  // inside is for what lies under it (see `.de-hits`). A placeholder, and a shape that draws no outline, keep their box:
  // nothing else of them could be clicked.
  const hollow = !!s && lined.length > 0 && (isLine || !fill || fill.t === 'none') && (!el.text || (!!el.text.empty && !el.text.ph)) && !(editing && !editing.cell && editing.sid === el.sid)
  // (worked out only for a line that has ends: it reads the paths)
  const ends = el.stroke?.head || el.stroke?.tail ? lineEnds(parts, el) : {}
  // (of the box as it is now: also while its text is typed, and as another person sizes it)
  const frame = useMemo(() => frameOfText(el), [el])
  return (
    <div className="de-el" data-de-painting={painting} style={{ ...boxStyle(box), ...(boxed ? {} : shadowCss(el.shadow)) }} data-sid={el.sid !== undefined && el.text ? el.sid : undefined} data-top={el.top} data-unseen={el.unseen || undefined} {...(el.alt && !el.text ? { role: 'img', 'aria-label': el.alt } : {})}>
      {boxed && <div className="de-shadow" style={{ position: 'absolute', inset: 0, pointerEvents: 'none', ...boxed }} />}
      {el.effects && <EffectsFilter id={`fx${id}`} fx={el.effects} w={w} h={h} />}
      {((outline) => (el.effects ? <div style={{ position: 'absolute', inset: 0, filter: `url(#fx${id})` }}>{outline}</div> : outline))(
        isRect && !s && (solid || css) ? (
          // (a picture is mirrored with it, as in PowerPoint 2016; a pattern, and a picture that is not to turn with the shape, are not)
          <div style={{ position: 'absolute', inset: 0, ...(css ?? { background: solid }), transform: fill?.t === 'grad' || (fill?.t === 'img' && !fill.still) ? flipCss(box) : undefined }} />
        ) : (
          <>
            {css &&
              parts.map((p, i) =>
                p.fill === 'none' ? null : (
                  <div key={i} style={{ position: 'absolute', inset: 0, ...(p.fill ? fillCss(pathFill(fill!, p.fill), url, tile) : css), clipPath: isRect ? undefined : clipPathOf(p.d), transform: flipCss(box) }} />
                ),
              )}
            {(solid || s) && (
              <svg width={w} height={h} viewBox={`0 0 ${w} ${h}`} style={{ position: 'absolute', left: 0, top: 0, overflow: 'visible' }}>
                {s && (s.head || s.tail) && (
                  <defs>
                    {s.head && <Marker id={`h${id}`} s={s} end="head" />}
                    {s.tail && <Marker id={`t${id}`} s={s} end="tail" />}
                  </defs>
                )}
                {parts.map((p, i) => {
                  const paint = solid && p.fill !== 'none' ? (p.fill ? cssColor((pathFill(fill!, p.fill) as { c?: string }).c) : solid) : undefined
                  const line = p.stroke === false ? undefined : s
                  if (!paint && !line) return null
                  return (
                    <path
                      key={i}
                      d={p.d}
                      transform={flip}
                      fill={paint ?? 'none'}
                      fillRule="evenodd"
                      // (a compound line is the paths below: this one still carries the line's ends)
                      stroke={isCompound(line?.cmpd) ? 'none' : (cssColor(line?.c) ?? 'none')}
                      strokeWidth={line?.w}
                      strokeDasharray={line?.dash}
                      strokeLinejoin="round"
                      markerStart={line?.head && p === ends.head ? `url(#h${id})` : undefined}
                      markerEnd={line?.tail && p === ends.tail ? `url(#t${id})` : undefined}
                    />
                  )
                })}
                {/* (over the fill) */}
                {s && isCompound(s.cmpd) && lined.map((p, i) => <CompoundLine key={`c${i}`} d={p.d} line={s} transform={flip} />)}
              </svg>
            )}
          </>
        ),
      )}
      {editing && !editing.cell && editing.sid === el.sid ? <TextView text={editing.text} edit={editing.edit} upended={box.flipV} client={client} live={live} frame={frame} /> : el.text && <TextView text={el.text} upended={box.flipV} client={client} live={live} frame={frame} bare={(!el.fill || el.fill.t === 'none') && !el.stroke} />}
      {/* (the outline again, unseen: a thin one is 12px on the screen for the pointer, at any zoom) */}
      {hollow && (
        <svg className="de-hits" width={w} height={h} style={{ position: 'absolute', left: 0, top: 0, overflow: 'visible' }}>
          {lined.map((p, i) => <path key={i} d={p.d} transform={flip} fill="none" stroke="transparent" style={{ strokeWidth: `max(${s.w}px, calc(12px / var(--de-scale, 1)))` }} />)}
        </svg>
      )}
    </div>
  )
}

/** a chart drawn from its model at its frame's size; its placeholder box where it cannot be drawn */
function ChartView({ el }: { el: Extract<SlideEl, { t: 'chart' }> }) {
  const str = useStrings()
  const url = chartUrl(el.model, el.box.w, el.box.h)
  return (
    <div className="de-el" style={{ ...boxStyle(el.box), ...(url ? {} : { display: 'flex' }) }} data-top={el.top}>
      {url ? <img src={url} lang={el.alt ? undefined : langOf(str)} alt={el.alt ?? str.xlsx.drawings.chart} style={{ position: 'absolute', left: 0, top: 0, width: '100%', height: '100%' }} draggable={false} /> : <div className="de-ph" lang={langOf(str)} style={{ width: '100%', height: '100%' }}>{str.xlsx.drawings.chart}</div>}
    </div>
  )
}

/** `own`: the key a document's picture carries to the clipboard (see docx/own-pictures.ts) */
export function PicView({ el, client, live, own }: { el: Extract<SlideEl, { t: 'pic' }>; client: DocumentClient; live: boolean; own?: string }) {
  const file = useMediaUrl(client, el.target, live)
  // (one color made another is worked into the pixels, the rest of the effects with it; others are a filter)
  const keyed = el.fx?.change ? el.fx : undefined
  const url = usePaintedUrl(file, keyed, false)
  const str = useStrings()
  // (one for this copy of the picture: several viewers, and thumbnails, are on one page)
  const id = `fx${useId().replace(/:/g, '')}`
  const { box } = el
  let outline = pictureOutline(el, box.w, box.h)
  // what the frame makes of the bitmap, for a copy of the picture as it is seen (see common/copied-pictures.ts)
  const framing: Framing = { w: box.w, h: box.h, crop: el.crop, rot: box.rot, flipH: box.flipH, flipV: box.flipV, clip: outline?.areas }
  // Use the same SVG stroke as a cut picture: a CSS outline cannot express the dash lengths.
  // (an effect is of what is drawn inside the outline: a plain box is cut to one too, so that its line is in it)
  if (!outline && (el.stroke?.dash || el.effects)) {
    const rect = `M0 0H${box.w}V${box.h}H0Z`
    outline = { areas: [rect], line: rect }
  }
  const style: CSSProperties = { ...boxStyle(box), ...(outline ? {} : { overflow: 'hidden' }), ...shadowCss(el.shadow) }
  const top = el.top
  // a plain rectangle needs only a CSS outline
  const line = el.stroke && cssColor(el.stroke.c)
  if (el.stroke && !outline) style.outline = el.stroke.cmpd ? strokeCss(el.stroke) : `${el.stroke.w}px solid ${line ?? 'transparent'}`
  let img: CSSProperties = { position: 'absolute', left: 0, top: 0, width: '100%', height: '100%' }
  // (a cut picture is flipped with its outline, by the box that cuts it)
  const flip = outline ? undefined : flipCss(box)
  if (el.crop) {
    const [l, t, r, b] = el.crop
    const sw = box.w / Math.max(0.01, 1 - l - r)
    const sh = box.h / Math.max(0.01, 1 - t - b)
    // the cropped part is flipped in the frame: about the frame's centre, not the whole picture's
    img = { position: 'absolute', left: -l * sw, top: -t * sh, width: sw, height: sh, ...(flip ? { transformOrigin: `${l * sw + box.w / 2}px ${t * sh + box.h / 2}px` } : {}) }
  }
  if (flip) img.transform = flip
  const levels = keyed ? undefined : pictureSteps(el.fx)
  if (levels) img.filter = `url(#${id})`
  if (el.fx?.alpha !== undefined) img.opacity = el.fx.alpha
  const shown = url && url !== 'unsupported' ? <img src={url} data-oe-own={own} data-oe-frame={JSON.stringify(framing)} alt={el.alt ?? ''} style={img} draggable={false} /> : null
  return (
    <div className="de-el" style={style} data-top={top} data-de-painting={(file && !url) || undefined}>
      {levels && (
        <svg width="0" height="0" aria-hidden style={{ position: 'absolute' }}>
          <filter id={id} colorInterpolationFilters="sRGB">
            {levels.gray && <feColorMatrix type="matrix" values={`${`${LUMA.join(' ')} 0 0 `.repeat(3)}0 0 0 1 0`} />}
            {levels.levels.map((l, i) => (
              <feComponentTransfer key={i}>
                <feFuncR type="linear" slope={l.slope[0]} intercept={l.intercept[0]} />
                <feFuncG type="linear" slope={l.slope[1]} intercept={l.intercept[1]} />
                <feFuncB type="linear" slope={l.slope[2]} intercept={l.intercept[2]} />
              </feComponentTransfer>
            ))}
          </filter>
        </svg>
      )}
      {/* several areas cut to their union, which only an SVG clip path says */}
      {outline && outline.areas.length > 1 && (
        <svg width="0" height="0" aria-hidden style={{ position: 'absolute' }}>
          <clipPath id={`${id}c`} clipPathUnits="userSpaceOnUse">
            {outline.areas.map((d, i) => (
              <path key={i} d={d} clipRule="evenodd" />
            ))}
          </clipPath>
        </svg>
      )}
      {el.effects && <EffectsFilter id={`${id}e`} fx={el.effects} w={box.w} h={box.h} />}
      {((drawn) => (el.effects ? <div style={{ position: 'absolute', inset: 0, filter: `url(#${id}e)` }}>{drawn}</div> : drawn))(
        <>
          {outline ? (
            <div style={{ position: 'absolute', inset: 0, overflow: 'hidden', clipPath: outline.areas.length > 1 ? `url(#${id}c)` : clipPathOf(outline.areas[0]), transform: flipCss(box) }}>{shown}</div>
          ) : (
            shown
          )}
          {outline && line && (
            <svg width={Math.max(box.w, 1)} height={Math.max(box.h, 1)} style={{ position: 'absolute', left: 0, top: 0, overflow: 'visible' }}>
              {isCompound(el.stroke!.cmpd) ? (
                <CompoundLine d={outline.line} line={el.stroke!} transform={flipPath(box)} />
              ) : (
                <path d={outline.line} transform={flipPath(box)} fill="none" stroke={line} strokeWidth={el.stroke!.w} strokeDasharray={el.stroke!.dash} strokeLinejoin="round" />
              )}
            </svg>
          )}
        </>,
      )}
      {url === 'unsupported' && (
        <div className="de-ph" lang={langOf(str)} style={{ width: '100%', height: '100%' }}>
          {str.pptx.imageOf(el.target?.split('.').pop()?.toUpperCase() ?? '')}
        </div>
      )}
      {el.video && <div className="de-ph" lang={langOf(str)} style={{ position: 'absolute', right: 8, bottom: 8, padding: '2px 6px', border: 0, background: 'var(--de-tip-bg, rgba(0,0,0,.6))', color: 'var(--de-tip-ink, #fff)' }}>▶ {str.pptx.media}</div>}
    </div>
  )
}

// (a CSS `double` border needs three pixels to show as two lines)
function strokeCss(s: Stroke | undefined) {
  if (!s) return undefined
  let style = 'solid'
  if (s.cmpd) style = 'double'
  else if (s.dash) {
    // Only dot and sysDot have a single dash as long as the gap.
    const pattern = s.dash.split(' ')
    style = pattern.length === 2 && pattern[0] === pattern[1] ? 'dotted' : 'dashed'
  }
  return `${Math.max(s.cmpd ? 3 : 1, s.w)}px ${style} ${cssColor(s.c) ?? 'transparent'}`
}

/** the lines from corner to corner of a cell, under its text */
function Diagonals({ cell }: { cell: TCell }) {
  const lines = [[cell.tlbr, 0, 100] as const, [cell.bltr, 100, 0] as const].filter(([s]) => s)
  if (!lines.length) return null
  return (
    <svg className="de-diag" viewBox="0 0 100 100" preserveAspectRatio="none" aria-hidden>
      {lines.map(([s, y1, y2]) => (
        <line key={y1} x1={0} y1={y1} x2={100} y2={y2} vectorEffect="non-scaling-stroke" stroke={cssColor(s!.c)} strokeWidth={Math.max(1, s!.w)} strokeDasharray={s!.dash?.split(' ').map((n) => Number(n) * Math.max(1, s!.w)).join(' ')} />
      ))}
    </svg>
  )
}

function CellView({ cell, client, live, h, sid, at, editing }: { cell: TCell; client: DocumentClient; live: boolean; h: number; sid?: number; at: [number, number]; editing?: SlideEditing }) {
  const { url, painting, tile } = useFillUrl(client, cell.fill, live)
  const fill = fillCss(cell.fill, url, tile)
  const own = editing && editing.sid === sid && editing.cell?.[0] === at[0] && editing.cell[1] === at[1]
  return (
    <td
      data-de-painting={painting}
      data-sid={sid !== undefined && cell.text ? sid : undefined}
      data-cell={sid !== undefined && cell.text ? `${at[0]},${at[1]}` : undefined}
      colSpan={cell.colSpan > 1 ? cell.colSpan : undefined}
      rowSpan={cell.rowSpan > 1 ? cell.rowSpan : undefined}
      // (the table says which way its columns go; the text of a cell goes by its paragraphs)
      style={{ ...(fill ?? {}), direction: 'ltr', borderLeft: strokeCss(cell.bl), borderRight: strokeCss(cell.br), borderTop: strokeCss(cell.bt), borderBottom: strokeCss(cell.bb), height: h }}
    >
      <Diagonals cell={cell} />
      {own ? <TextView text={editing.text} flow={!editing.text.vert} edit={editing.edit} client={client} live={live} /> : cell.text && !cell.text.empty && <TextView text={cell.text} flow={!cell.text.vert} client={client} live={live} />}
    </td>
  )
}

function TableView({ el, client, live, editing }: { el: Extract<SlideEl, { t: 'table' }>; client: DocumentClient; live: boolean; editing?: SlideEditing }) {
  return (
    <div className="de-el" style={{ ...boxStyle(el.box), height: 'auto' }} data-top={el.top}>
      <table className="de-stbl" aria-label={el.alt} dir={el.rtl ? 'rtl' : undefined}>
        <colgroup>
          {el.cols.map((w, i) => (
            <col key={i} style={{ width: w }} />
          ))}
        </colgroup>
        <tbody>
          {el.rows.map((r, ri) => (
            <tr key={ri}>
              {r.cells.map((c, ci) => (c.hidden ? null : <CellView key={ci} cell={c} client={client} live={live} h={r.h} sid={el.sid} at={[ri, ci]} editing={editing} />))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  )
}

/**
 * A diagram's drawing: one object, at its frame. What it holds is placed in the space it was laid out for, and has no
 * `data-top` of its own, so a click on any of it is a click on the frame.
 */
export function DiagramView({ el, client, live, own }: { el: Extract<SlideEl, { t: 'diagram' }>; client: DocumentClient; live: boolean; own?: { at: number; key: string } }) {
  const at = fitDiagram(el)
  return (
    <div className="de-el de-dgm" style={boxStyle(el.box)} data-top={el.top} {...(el.alt ? { role: 'img', 'aria-label': el.alt } : {})}>
      <div style={{ position: 'absolute', left: 0, top: 0, width: el.w, height: el.h, transformOrigin: '0 0', transform: at.k === 1 ? undefined : `translate(${at.x}px, ${at.y}px) scale(${at.k})` }}>
        <Els els={el.els} client={client} live={live} own={own} />
      </div>
    </div>
  )
}

/**
 * What names each element from one drawing of the slide to the next: the element, not its place, so that the text open
 * in one stays open, and keeps the keyboard, when others are put in, taken out or grouped with it. That is the id of its
 * own where it has one (`sid`); `top` is that of its group once it is in one. One that says none, or an id a second time,
 * is told by how many of the same there were before it.
 */
export function elKeys(els: SlideEl[]): string[] {
  const seen = new Map<string, number>()
  return els.map((el) => {
    const name = 'sid' in el && el.sid !== undefined ? `s${el.sid}` : `t${el.top}`
    const n = seen.get(name) ?? 0
    seen.set(name, n + 1)
    return `${name}:${n}`
  })
}

/** elements one over the other, each with what a click on it does in a slide show */
function Els({ els, client, live, editing, own }: { els: SlideEl[]; client: DocumentClient; live: boolean; editing?: SlideEditing; own?: { at: number; key: string } }) {
  const keys = elKeys(els)
  return els.map((el, i) => {
    const key = keys[i]
    const view = own && own.at === i && el.t === 'pic' ? <PicView key={key} el={el} client={client} live={live} own={own.key} /> : <ElView key={key} el={el} client={client} live={live} editing={editing} />
    const data = el.action && actionData(el.action)
    // (a box of no size of its own: the element is placed in the slide as before)
    return data ? (
      <div key={key} style={{ display: 'contents' }} {...data}>
        {view}
      </div>
    ) : (
      view
    )
  })
}

function ElView({ el, client, live, editing }: { el: SlideEl; client: DocumentClient; live: boolean; editing?: SlideEditing }) {
  switch (el.t) {
    case 'shape':
      return <ShapeView el={el} client={client} live={live} editing={editing} />
    case 'pic':
      return <PicView el={el} client={client} live={live} />
    case 'table':
      return <TableView el={el} client={client} live={live} editing={editing} />
    case 'chart':
      return <ChartView el={el} />
    case 'diagram':
      return <DiagramView el={el} client={client} live={live} />
    case 'placeholder':
      return (
        <div className="de-el de-ph" style={{ ...boxStyle(el.box), display: 'flex' }} data-top={el.top} title={el.alt}>
          {el.label}
        </div>
      )
  }
}

export interface SlideViewProps {
  model: SlideModel
  client: DocumentClient
  scale: number
  /** load media (false for far-away thumbnails) */
  live?: boolean
  editing?: SlideEditing
  /** extra layer drawn in slide coordinates (selection handles) */
  overlay?: ReactNode
}

export const SlideView = memo(function SlideView({ model, client, scale, live = true, editing, overlay }: SlideViewProps) {
  const { url, painting, tile } = useFillUrl(client, model.bg, live)
  const bg = fillCss(model.bg, url, tile)
  const tabs = useTabStops(model, editing?.text)
  return (
    <div ref={tabs} data-de-painting={painting} className={model.hidden ? 'de-slide de-hidden-slide' : 'de-slide'} style={{ width: model.w * scale, height: model.h * scale, imageOrientation: photoTurn(client.info) }}>
      <div className="de-slide-inner" style={{ width: model.w, height: model.h, transform: `scale(${scale})`, ['--de-scale' as string]: scale, background: 'var(--de-page, #fff)', ...(bg ?? {}) }}>
        <Els els={model.els} client={client} live={live} editing={editing} />
        {overlay}
      </div>
    </div>
  )
})

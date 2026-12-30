/**
 * The shapes of VML (`w:pict`: Word 2007 and before, and files converted from `.doc`) written as the DrawingML that
 * says the same, so that one reader and one drawing rule serve both (`shapes.ts`). Every number is bounded; colors
 * come out as six hex digits or not at all.
 */
import { presetOf } from '../legacy/art/geometry'
import { desc, kid, type XEl } from '../xml'

const EMU_PT = 12700
/** no length is more than this (pt), and no drawing holds more shapes or deeper groups */
const MAX_PT = 100_000
const MAX_SHAPES = 2000
const MAX_GROUPS = 16

const COLORS: Record<string, string> = {
  aqua: '00ffff', black: '000000', blue: '0000ff', fuchsia: 'ff00ff', gray: '808080', grey: '808080', green: '008000', lime: '00ff00',
  maroon: '800000', navy: '000080', olive: '808000', purple: '800080', red: 'ff0000', silver: 'c0c0c0', teal: '008080', white: 'ffffff', yellow: 'ffff00',
  window: 'ffffff', windowtext: '000000', buttonface: 'f0f0f0', buttontext: '000000', infobackground: 'ffffe1', infotext: '000000',
}

/**
 * A VML color as '#rrggbb': `#rrggbb`, `#rgb`, a name, each with anything after it (the index in a palette, `[4]`);
 * and `fill darken(n)` / `fill lighten(n)`, which change the color `of` by n of 255
 */
export function vmlColor(v: string | undefined, of?: string): string | undefined {
  const [c, how] = v?.trim().toLowerCase().split(/\s+/) ?? []
  if (!c) return undefined
  if (/^#[0-9a-f]{6}$/.test(c)) return c
  if (/^#[0-9a-f]{3}$/.test(c)) return '#' + [...c.slice(1)].map((x) => x + x).join('')
  if (c === 'fill' || c === 'line') {
    const m = /^(darken|lighten)\((\d{1,3})\)$/.exec(how ?? '')
    if (!of || !m) return of
    const k = Math.min(255, Number(m[2])) / 255
    const mix = (x: number) => Math.round(m[1] === 'darken' ? x * k : 255 - (255 - x) * k)
    return '#' + [1, 3, 5].map((i) => mix(parseInt(of.slice(i, i + 2), 16)).toString(16).padStart(2, '0')).join('')
  }
  return Object.hasOwn(COLORS, c) ? '#' + COLORS[c] : undefined
}

const bound = (v: number) => (Number.isFinite(v) ? Math.max(-MAX_PT, Math.min(MAX_PT, v)) : 0)
/** a number of a group's own coordinates: only their proportions count, so they are written as if they were pt */
const own = (v: string | number | undefined) => (Number.isFinite(Number(v)) ? Math.max(-1e7, Math.min(1e7, Number(v))) : 0)

/** a length with its unit, in pt; a number without one is of px */
function length(v: string | undefined): number | undefined {
  const m = /^\s*(-?[\d.]+)\s*(pt|in|px|cm|mm|pc)?\s*$/i.exec(v ?? '')
  if (!m) return undefined
  const unit = { pt: 1, in: 72, cm: 72 / 2.54, mm: 72 / 25.4, pc: 12, px: 0.75 }[(m[2] ?? 'px').toLowerCase() as 'pt']
  return bound(Number(m[1]) * unit)
}

/** a fraction: `0.5`, `50%`, or in 65536ths with `f` */
function fraction(v: string | undefined): number | undefined {
  if (v === undefined) return undefined
  const n = v.endsWith('f') ? Number(v.slice(0, -1)) / 65536 : v.endsWith('%') ? Number(v.slice(0, -1)) / 100 : Number(v)
  return Number.isFinite(n) ? Math.max(0, Math.min(1, n)) : undefined
}

function styleOf(el: XEl): (name: string) => string | undefined {
  const props = new Map<string, string>()
  for (const part of (el.a.style ?? '').split(';')) {
    const at = part.indexOf(':')
    if (at > 0) props.set(part.slice(0, at).trim().toLowerCase(), part.slice(at + 1).trim())
  }
  return (name) => props.get(name)
}

const node = (n: string, a: Record<string, string> = {}, c: (XEl | undefined)[] = []): XEl => ({ n, a, c: c.filter((x): x is XEl => !!x), t: '' })
const off = (v: string | undefined) => /^(f|false|0)$/i.test(v ?? '')
const on = (v: string | undefined) => /^(t|true|1)$/i.test(v ?? '')
const whole = (v: number) => String(Math.round(v))

const SHAPES = new Set(['group', 'rect', 'roundrect', 'oval', 'line', 'shape'])

/** the shape type of a `v:shape`: its own `o:spt` (the reader leaves prefixes out), that of its `v:shapetype` beside it, else what the type's name says */
function typeOf(el: XEl, types: Map<string, XEl>): { spt?: number; type?: XEl } {
  const ref = el.a.type?.replace(/^#/, '')
  const type = ref ? types.get(ref) : undefined
  const n = Number(el.a.spt ?? type?.a.spt ?? /_t(\d+)$/.exec(ref ?? '')?.[1])
  return { ...(Number.isInteger(n) && n > 0 ? { spt: n } : {}), ...(type ? { type } : {}) }
}

/** what a shape is filled with and outlined by, its own saying over its type's; VML fills white and outlines black */
function paint(el: XEl, type: XEl | undefined): XEl[] {
  const at = (name: string) => el.a[name] ?? type?.a[name]
  const fill = kid(el, 'fill') ?? kid(type, 'fill')
  const line = kid(el, 'stroke') ?? kid(type, 'stroke')
  const color = (hex: string, opacity: number | undefined) => node('solidFill', {}, [node('srgbClr', { val: hex.slice(1) }, opacity !== undefined && opacity < 1 ? [node('alpha', { val: whole(opacity * 100000) })] : [])])
  const filled = !(off(at('filled')) || off(fill?.a.on))
  const inside = vmlColor(at('fillcolor')) ?? vmlColor(fill?.a.color) ?? '#ffffff'
  const stroked = !(off(at('stroked')) || off(line?.a.on))
  const ln: XEl[] = []
  if (stroked) {
    ln.push(color(vmlColor(at('strokecolor'), inside) ?? vmlColor(line?.a.color) ?? '#000000', fraction(line?.a.opacity)))
    const dash = line?.a.dashstyle?.toLowerCase()
    const dashes: Record<string, string> = { dash: 'dash', dot: 'sysDot', '1 1': 'sysDot', dashdot: 'dashDot', longdash: 'lgDash', longdashdot: 'lgDashDot', longdashdotdot: 'lgDashDotDot', shortdash: 'sysDash', shortdot: 'sysDot', shortdashdot: 'sysDashDot', shortdashdotdot: 'sysDashDotDot' }
    if (dash && Object.hasOwn(dashes, dash)) ln.push(node('prstDash', { val: dashes[dash] }))
    const ends: Record<string, string> = { block: 'triangle', classic: 'stealth', diamond: 'diamond', oval: 'oval', open: 'arrow' }
    const size = (v: string | undefined) => (v === 'narrow' || v === 'short' ? 'sm' : v === 'wide' || v === 'long' ? 'lg' : 'med')
    for (const [end, tag] of [['start', 'headEnd'], ['end', 'tailEnd']]) {
      const kind = line?.a[`${end}arrow`]
      if (kind && Object.hasOwn(ends, kind)) ln.push(node(tag, { type: ends[kind], w: size(line!.a[`${end}arrowwidth`]), len: size(line!.a[`${end}arrowlength`]) }))
    }
  }
  const weight = length(at('strokeweight') ?? line?.a.weight) ?? 0.75
  // (a fill that is a picture is that picture over the shape: a color in its place would hide what is under it)
  const image = fill?.a['r:id']
  const inner = !filled ? node('noFill') : image ? node('blipFill', {}, [node('blip', { 'r:embed': image }), node('stretch', {}, [node('fillRect')])]) : color(inside, fraction(fill?.a.opacity))
  return [inner, node('ln', { w: whole(Math.max(0, weight) * EMU_PT) }, stroked ? ln : [node('noFill')])]
}

/** the text of a shape and where it stands, as `wps:txbx` and `wps:bodyPr` */
function text(el: XEl, fits: boolean): XEl[] {
  const box = kid(el, 'textbox')
  const content = desc(box, 'txbxContent')
  if (!box || !content) return []
  const shape = styleOf(el)
  const own = styleOf(box)
  const a: Record<string, string> = {}
  box.a.inset?.split(',').slice(0, 4).forEach((v, i) => {
    const n = length(v.trim() && /^-?[\d.]+$/.test(v.trim()) ? `${v.trim()}px` : v)
    if (n !== undefined) a[['lIns', 'tIns', 'rIns', 'bIns'][i]] = whole(n * EMU_PT)
  })
  const anchor = shape('v-text-anchor')
  if (anchor?.startsWith('middle')) a.anchor = 'ctr'
  else if (anchor?.startsWith('bottom')) a.anchor = 'b'
  if (own('layout-flow') === 'vertical') a.vert = own('mso-layout-flow-alt') === 'bottom-to-top' ? 'vert270' : 'vert'
  const grows = fits || on(own('mso-fit-shape-to-text'))
  return [node('txbx', {}, [content]), node('bodyPr', a, [node(grows ? 'spAutoFit' : 'noAutofit')])]
}

export interface VmlShape {
  /** the shape or group as `wps:wsp` / `wpg:wgp` / `pic:pic` */
  node: XEl
  /** its size, pt */
  w: number
  h: number
  /** a line's: how far from its `style`'s place its box is, pt */
  dx: number
  dy: number
  /** the element it is made of: its `style` places it */
  from: XEl
  /** a horizontal rule (`o:hr`): the share of the text's width it takes where it has no width of its own, and its color */
  rule?: { share: number; color: string }
}

interface Walk {
  types: Map<string, XEl>
  count: number
  /** a group's WordArt is given its place (see `vmlShape`) */
  art: boolean
}

/** a shape's `rotation` in degrees clockwise: a number of them, or of 65536ths with `fd` */
export function vmlRotation(v: string | undefined): number {
  const spin = Number(v?.replace(/fd$/, ''))
  return Number.isFinite(spin) ? (v?.endsWith('fd') ? spin / 65536 : spin) % 360 : 0
}

/**
 * One shape; `unit`: a group's children are placed in its own numbers, without units; `member`: one of several beside
 * each other in a `w:pict`, whose picture is drawn with the others
 */
function shape(el: XEl, walk: Walk, depth: number, unit: boolean, member = false): VmlShape | undefined {
  if (++walk.count > MAX_SHAPES || depth > MAX_GROUPS) return undefined
  const style = styleOf(el)
  // (what is hidden is drawn nowhere, with all a group of it holds)
  if (vmlHidden(el)) return undefined
  const size = (v: string | undefined) => (unit ? own(v) : length(v)) ?? 0
  let w = Math.max(0, size(style('width')))
  let h = Math.max(0, size(style('height')))
  let x = unit ? size(style('left')) : 0
  let y = unit ? size(style('top')) : 0
  let dx = 0
  let dy = 0
  let flip = style('flip') ?? ''
  const rot = vmlRotation(style('rotation'))
  const xfrm = () =>
    node('xfrm', { ...(rot ? { rot: whole(rot * 60000) } : {}), ...(flip.includes('x') ? { flipH: '1' } : {}), ...(flip.includes('y') ? { flipV: '1' } : {}) }, [
      node('off', { x: whole(x * EMU_PT), y: whole(y * EMU_PT) }),
      node('ext', { cx: whole(w * EMU_PT), cy: whole(h * EMU_PT) }),
    ])
  if (el.n === 'group') {
    const pair = (v: string | undefined, def: number) => (v ? v.split(',') : []).concat(['', '']).slice(0, 2).map((n) => (n.trim() ? own(n) : def))
    const [ox, oy] = pair(el.a.coordorigin, 0)
    const [cw, ch] = pair(el.a.coordsize, 1000)
    const children: XEl[] = []
    for (const c of el.c) {
      if (!SHAPES.has(c.n)) continue
      const child = shape(c, walk, depth + 1, true)
      if (child) children.push(child.node)
    }
    // (the size of a group inside a group is in the outer group's numbers)
    const attrs = xfrm()
    attrs.c.push(node('chOff', { x: whole(ox * EMU_PT), y: whole(oy * EMU_PT) }), node('chExt', { cx: whole(cw * EMU_PT), cy: whole(ch * EMU_PT) }))
    return { node: node('wgp', {}, [node('grpSpPr', {}, [attrs]), ...children]), w, h, dx, dy, from: el }
  }
  const image = kid(el, 'imagedata')
  if (image) {
    // (a picture of its own is read by its own path; one of a group is a `pic:pic`)
    if (!(unit || member) || !image.a['r:id']) return undefined
    const pic = node('pic', {}, [node('blipFill', {}, [node('blip', { 'r:embed': image.a['r:id'] })]), node('spPr', {}, [xfrm()])])
    return { node: pic, w, h, dx, dy, from: el }
  }
  const words = kid(el, 'textpath')
  if (words && !off(words.a.on)) {
    if (!walk.art || !(unit || member) || !artPath(el)) return undefined
    // (a frame that draws nothing, with the shape where a text box has its text: read as one, it says where the WordArt is)
    const spPr = node('spPr', {}, [xfrm(), node('prstGeom', { prst: 'rect' }, [node('avLst')]), node('noFill'), node('ln', {}, [node('noFill')])])
    return { node: node('wsp', {}, [spPr, node('txbx', {}, [node('txbxContent', {}, [el])]), node('bodyPr')]), w, h, dx, dy, from: el }
  }
  let prst = el.n === 'oval' ? 'ellipse' : el.n === 'line' ? 'line' : el.n === 'roundrect' ? 'roundRect' : 'rect'
  let adj: XEl | undefined
  let type: XEl | undefined
  const boxed = !!desc(kid(el, 'textbox'), 'txbxContent')
  if (el.n === 'shape') {
    const t = typeOf(el, walk.types)
    type = t.type
    const spt = t.spt
    // a picture frame, a control, WordArt: not shapes; a path of its own is not read, but for the text it holds
    if (spt === 75 || spt === 201 || (spt !== undefined && spt >= 136 && spt <= 175)) return undefined
    if (spt === undefined && !boxed) return undefined
    if (spt !== undefined) prst = presetOf(spt)
  }
  if (el.n === 'roundrect') {
    const arc = fraction(el.a.arcsize)
    if (arc !== undefined) adj = node('gd', { name: 'adj', fmla: `val ${whole(Math.min(0.5, arc) * 100000)}` })
  }
  if (el.n === 'line') {
    const point = (v: string | undefined) => (v ?? '0,0').split(',').concat(['0']).slice(0, 2).map((n) => (unit ? own(n) : (length(n) ?? 0)))
    const [ax, ay] = point(el.a.from)
    const [bx, by] = point(el.a.to ?? (unit ? '10,10' : '10pt,10pt'))
    w = Math.abs(bx - ax)
    h = Math.abs(by - ay)
    flip = (bx < ax ? 'x' : '') + (by < ay ? 'y' : '')
    if (unit) (x = Math.min(ax, bx)), (y = Math.min(ay, by))
    else (dx = Math.min(ax, bx)), (dy = Math.min(ay, by))
  }
  const rule = on(el.a.hr)
  const color = vmlColor(el.a.fillcolor) ?? '#a0a0a0'
  const painted = rule ? [node('solidFill', {}, [node('srgbClr', { val: color.slice(1) })]), node('ln', {}, [node('noFill')])] : paint(el, type)
  const spPr = node('spPr', {}, [xfrm(), node('prstGeom', { prst }, [node('avLst', {}, adj ? [adj] : [])]), ...painted])
  const out: VmlShape = { node: node('wsp', {}, [spPr, ...text(el, !unit && !h)]), w, h, dx, dy, from: el }
  if (rule && !unit) {
    const share = Number(el.a.hrpct)
    out.rule = { share: share > 0 ? Math.min(1, share / 1000) : 1, color }
  }
  return out
}

/** where an absolute shape's `style` puts it, pt; undefined for one that stands in the line */
function placedAt(el: XEl): { x: number; y: number } | undefined {
  const style = styleOf(el)
  if (style('position')?.toLowerCase() !== 'absolute') return undefined
  const at = (name: string) => length(style(name)) ?? 0
  return { x: at('margin-left') + at('left'), y: at('margin-top') + at('top') }
}

/** whether an element's `style` says `visibility:hidden` */
export const vmlHidden = (el: XEl) => styleOf(el)('visibility')?.toLowerCase() === 'hidden'

/** the shape elements of a `w:pict` (or `w:object`) */
export const vmlElements = (pict: XEl): XEl[] => pict.c.filter((c) => SHAPES.has(c.n))

/** the text path of a shape that is WordArt: one with a text (that of a `v:shapetype` has none), and not said to be off */
export function artPath(el: XEl): XEl | undefined {
  const words = kid(el, 'textpath')
  return words?.a.string?.trim() && !off(words.a.on) ? words : undefined
}

/** the WordArt among these shapes and in their groups, but what is hidden */
export function vmlArt(els: XEl[], depth = 0): XEl[] {
  return els.flatMap((el) => (vmlHidden(el) || depth > MAX_GROUPS ? [] : el.n === 'group' ? vmlArt(vmlElements(el), depth + 1) : artPath(el) ? [el] : []))
}

/**
 * What the shapes of a `w:pict` draw (`only`: of so many of them): the one shape or group, or all of them as a group,
 * those in the line beside each other. Undefined where it is a picture, WordArt, or nothing read here. `art`: WordArt of a
 * group is a text box that holds the shape itself; without it, it is left out.
 */
export function vmlShape(pict: XEl, only = vmlElements(pict), art = false): VmlShape | undefined {
  const types = new Map(pict.c.filter((c) => c.n === 'shapetype' && c.a.id).map((c) => [c.a.id, c]))
  const walk: Walk = { types, count: 0, art }
  if (only.length < 2) return only[0] && shape(only[0], walk, 0, false)
  let next = 0
  const members: { got: VmlShape; x: number; y: number; floats: boolean }[] = []
  for (const el of only) {
    const got = shape(el, walk, 1, false, true)
    if (!got) continue
    const at = placedAt(got.from)
    members.push({ got, x: (at?.x ?? next) + got.dx, y: (at?.y ?? 0) + got.dy, floats: !!at })
    if (!at) next += got.w
  }
  if (!members.length) return undefined
  const left = Math.min(...members.map((m) => m.x))
  const top = Math.min(...members.map((m) => m.y))
  const w = bound(Math.max(...members.map((m) => m.x + m.got.w)) - left)
  const h = bound(Math.max(...members.map((m) => m.y + m.got.h)) - top)
  const emu = (v: number) => whole(v * EMU_PT)
  for (const { got, x, y } of members) {
    const off = desc(got.node, 'off')
    if (off) off.a = { x: emu(x), y: emu(y) }
  }
  const xfrm = node('xfrm', {}, [node('off', { x: emu(left), y: emu(top) }), node('ext', { cx: emu(w), cy: emu(h) }), node('chOff', { x: emu(left), y: emu(top) }), node('chExt', { cx: emu(w), cy: emu(h) })])
  // (the group floats as its first floating member does, from where the group's own corner is)
  const lead = members.find((m) => m.floats) ?? members[0]
  const from = placedAt(lead.got.from)
  return { node: node('wgp', {}, [node('grpSpPr', {}, [xfrm]), ...members.map((m) => m.got.node)]), w, h, dx: from ? left - from.x : 0, dy: from ? top - from.y : 0, from: lead.got.from }
}

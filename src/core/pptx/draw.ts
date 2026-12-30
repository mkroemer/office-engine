/**
 * A slide as a page of drawing commands (#46): shapes, pictures, tables and text placed as the viewer places them
 * (`SlideView`), text laid out in the host's font files. A PDF or SVG backend paints the page.
 */
import type { FontBook } from '../font/book'
import { bounds, multiply, parseColor, parsePath, rectPath, rotate, scale, transformPath, translate, IDENTITY } from '../draw/path'
import { decodeGif, decodePng, imageLoader, jpegInfo, sniffImage } from '../draw/image'
import { svgItems } from '../draw/svg-in'
import { layoutParagraphs, type LaidOut, type ParaSpec, type RunStyle } from '../draw/text'
import { renderChart } from '../xlsx/chart-svg'
import type { DrawItem, ImageData, Matrix, Page, Paint, Rgba, Seg, StrokeStyle } from '../draw/types'
import { openHref } from '../url'
import { servingFont, symbolFontOf, symbolText } from '../draw/symbol'
import { symbolTyped } from '../symbol'
import { LINE_GEOMS, lineEnds, pictureOutline, shapeParts, subpaths } from './geometry'
import { compoundLines, isCompound } from './lines'
import { fitDiagram, gradStops, paintPixels, pathFill, patternMix, pictureSteps, rectGradient, type PictureSteps } from './paint'
import { pictureShadow, png, type PictureShadow } from './shadow'
import { ALIGN, tileSize } from './picfill'
import { plainNumber } from './numbering'
import { frameOfText, heightFor, type Margins } from './textframe'
import { underlineOf } from './underline'
import type { Box, Effects, EndSize, Fill, PicFx, Shadow, SlideEl, SlideModel, Stroke, TCell, TextBody, Tiling, TRun } from './types'

/** the directions of text that is laid out turned (`a:bodyPr vert`, `a:tcPr vert`) */
const VERTICAL = new Set(['vert', 'eaVert', 'vert270', 'mongolianVert', 'wordArtVertRtl'])

/** characters of a symbol font as the file has them (split by it, they come out on their own) */
const SYMBOLS = /([\uF020-\uF0FF])/

export interface SlideDrawOptions {
  /** the host's font files */
  fonts: FontBook
  /** a part's bytes (pictures), by its name in the package */
  part: (name: string) => Promise<Uint8Array | null>
  /** the font of text that names none (default Calibri, as PowerPoint's default theme) */
  defaultFont?: string
  onWarning?: (text: string) => void
  /** what the slides of one export share (`slideShare()`): without it a slide is drawn on its own */
  share?: SlideShare
}

/**
 * What the slides drawn for one file share: the shadows of pictures already worked out (a logo on every slide is
 * unpacked once), and how many tiles of tiled pictures were drawn (see `MAX_TILES_ALL`)
 */
export interface SlideShare {
  shadows: Map<string, Promise<PictureShadow | 'opaque' | null>>
  /** pictures recolored already */
  painted: Map<string, Promise<ImageData>>
  tiles: number
}

export const slideShare = (): SlideShare => ({ shadows: new Map(), painted: new Map(), tiles: 0 })

const PT = 96 / 72
const BLACK: Rgba = { r: 0, g: 0, b: 0, a: 1 }
const WHITE: Rgba = { r: 255, g: 255, b: 255, a: 1 }

/** Lays out one slide as a page. */
export async function slidePage(slide: SlideModel, opts: SlideDrawOptions): Promise<Page> {
  const d = new SlideDrawer(opts)
  const items: DrawItem[] = []
  const all = rectPath(0, 0, slide.w, slide.h)
  // the page is white under a background that lets it through
  items.push({ t: 'path', d: all, fill: { t: 'color', color: WHITE } })
  if (slide.bg) items.push(...(await d.fill(slide.bg, all, { x: 0, y: 0, w: slide.w, h: slide.h })))
  for (const el of slide.els) if (!(el.t === 'shape' && el.unseen)) items.push(...(await d.element(el)))
  return { w: slide.w, h: slide.h, items: [{ t: 'group', clip: all, items }], ...(slide.title ? { title: slide.title } : {}) }
}

/** one element of a slide's model, or of a document's diagram, as drawing commands */
export const elementItems = (el: SlideEl, opts: SlideDrawOptions): Promise<DrawItem[]> => new SlideDrawer(opts).element(el)

class SlideDrawer {
  /** (a part that cannot be read leaves its picture out, not the slide) */
  private image = imageLoader(
    (name) => this.opts.part(name),
    (msg) => this.warn(msg),
  )
  private share: SlideShare
  /** tiles of tiled pictures drawn on this slide */
  private tiled = 0

  constructor(private opts: SlideDrawOptions) {
    this.share = opts.share ?? slideShare()
  }

  private warn(text: string) {
    this.opts.onWarning?.(text)
  }

  async element(el: SlideEl): Promise<DrawItem[]> {
    switch (el.t) {
      case 'shape':
        return this.shape(el)
      case 'pic':
        return this.picture(el)
      case 'table':
        return this.table(el)
      case 'chart': {
        // the viewer's chart picture, read back as drawing commands
        const w = Math.max(1, Math.round(el.box.w))
        const h = Math.max(1, Math.round(el.box.h))
        try {
          const items = await svgItems(renderChart(el.model, w, h), this.opts.fonts, { width: el.box.w, height: el.box.h, onMissing: (f) => this.missing(f) })
          return [{ t: 'group', transform: boxMatrix(el.box), items }]
        } catch (e) {
          this.warn(`A chart could not be drawn: ${(e as Error).message}`)
          return []
        }
      }
      case 'diagram': {
        const items: DrawItem[] = []
        for (const e of el.els) if (!(e.t === 'shape' && e.unseen)) for (const item of await this.element(e)) items.push(item)
        const at = fitDiagram(el)
        return [{ t: 'group', transform: boxMatrix(el.box), items: [{ t: 'group', transform: multiply(scale(at.k), translate(at.x, at.y)), items }] }]
      }
      case 'placeholder':
        this.warn(`${el.label} is not drawn in a PDF`)
        return []
    }
  }

  /**
   * `pictureShadow`, worked out once for a picture drawn the same way again (on this slide, or on another slide of
   * the same export): unpacking the picture is most of the work, and a picture of a layout is on every slide
   */
  private shadowOf(image: ImageData, color: Rgba, blur: number, w: number, h: number, cut?: { name: string; inside: (u: number, v: number) => boolean }): Promise<PictureShadow | 'opaque' | null> {
    if (!image.key) return pictureShadow(image, color, blur, w, h, cut)
    const key = `${image.key}\n${w}x${h}:${blur}:${cut?.name ?? 'all'}:${color.r},${color.g},${color.b},${color.a}`
    let p = this.share.shadows.get(key)
    if (!p) {
      p = pictureShadow(image, color, blur, w, h, cut)
      this.share.shadows.set(key, p)
    }
    return p
  }

  /** a picture stretched over a box: SVG pictures as drawing commands, others as they are */
  private async picItem(image: ImageData, x: number, y: number, w: number, h: number): Promise<DrawItem> {
    if (image.type === 'image/svg+xml') {
      try {
        const items = await svgItems(new TextDecoder().decode(image.bytes), this.opts.fonts, { width: w, height: h, onMissing: (f) => this.missing(f) })
        return { t: 'group', transform: translate(x, y), items }
      } catch (e) {
        this.warn(`An SVG picture could not be drawn: ${(e as Error).message}`)
        return { t: 'group', items: [] }
      }
    }
    return { t: 'image', image, x, y, w, h }
  }

  /** a fill painted inside `clip`, `box` the area a picture or gradient spans */
  async fill(fill: Fill, clip: Seg[], box: { x: number; y: number; w: number; h: number }, rule?: 'evenodd'): Promise<DrawItem[]> {
    if (fill.t === 'solid') {
      // a pattern: its two colors mixed as much as it covers (its dots are a few device pixels, too fine to draw)
      const c = parseColor(fill.patt ? patternMix(fill.c, fill.patt.bg, fill.patt.prst) : fill.c)
      return c ? [{ t: 'path', d: clip, fill: { t: 'color', color: c }, ...(rule ? { rule } : {}) }] : []
    }
    if (fill.t === 'grad') {
      const stops = fill.rect && gradStops(fill.css)
      if (stops?.length) {
        const items = rectGradient(stops, fill.rect!, box.w, box.h).map(({ points, line: [x0, y0, x1, y1], stops }): DrawItem => ({
          t: 'path',
          d: [...points.map(([x, y], i) => ({ k: i ? ('L' as const) : ('M' as const), x: box.x + x, y: box.y + y })), { k: 'Z' as const }],
          fill: { t: 'linear', x0: box.x + x0, y0: box.y + y0, x1: box.x + x1, y1: box.y + y1, stops },
        }))
        return [{ t: 'group', clip, ...(rule ? { clipRule: rule } : {}), items }]
      }
      const paint = gradient(fill.css, box)
      return paint ? [{ t: 'path', d: clip, fill: paint, ...(rule ? { rule } : {}) }] : []
    }
    if (fill.t === 'img') {
      const file = await this.image(fill.target)
      if (!file) return []
      const image = fill.fx ? await this.recolored(file, fill.fx) : file
      const tiles = fill.tile ? this.tiles(image, fill.tiling, clip, box) : null
      const at = fill.at ?? [0, 0, 1, 1]
      const item: DrawItem = { t: 'group', clip, ...(rule ? { clipRule: rule } : {}), items: tiles ?? [await this.picItem(image, box.x + at[0] * box.w, box.y + at[1] * box.h, at[2] * box.w, at[3] * box.h)] }
      // (the picture alone is see-through, not what is drawn over it)
      return [fill.fx?.alpha === undefined ? item : { t: 'group', opacity: fill.fx.alpha, items: [item] }]
    }
    return []
  }

  /**
   * A tiled picture: copies of it at its own size (a pixel a px) times the tile's scale, from the corner `algn` names
   * moved by the offset, every other one mirrored when `flip` says; null (stretched) when its size is not known or the
   * copies would be too many
   */
  private tiles(image: ImageData, t: Tiling | undefined, clip: Seg[], box: { x: number; y: number; w: number; h: number }): DrawItem[] | null {
    const size = tileSize(image.bytes, t)
    const b = bounds(clip) ?? [box.x, box.y, box.x + box.w, box.y + box.h]
    if (!size) return null
    const [tw, th] = size
    if (!(tw >= 0.5 && th >= 0.5)) return null
    const [ax, ay] = ALIGN[t?.algn ?? 'tl'] ?? [0, 0]
    const fx = t?.flip === 'x' || t?.flip === 'xy'
    const fy = t?.flip === 'y' || t?.flip === 'xy'
    let ox = box.x + ax * box.w - ax * tw + (t?.tx ?? 0)
    let oy = box.y + ay * box.h - ay * th + (t?.ty ?? 0)
    // the origin moved by whole periods (two tiles where they are mirrored) to just before the shape: a far offset is
    // no longer a count of tiles to step through
    const px = fx ? 2 * tw : tw
    const py = fy ? 2 * th : th
    ox += Math.floor((b[0] - ox) / px) * px
    oy += Math.floor((b[1] - oy) / py) * py
    if (!Number.isFinite(ox) || !Number.isFinite(oy)) return null
    const i0 = Math.floor((b[0] - ox) / tw)
    const i1 = Math.ceil((b[2] - ox) / tw)
    const j0 = Math.floor((b[1] - oy) / th)
    const j1 = Math.ceil((b[3] - oy) / th)
    const count = (i1 - i0) * (j1 - j0)
    // (each tile is a drawing command of its own: a slide of many tiled shapes, or a file of many such slides, is not
    // to hold more of them than a page or a file can have a use for)
    if (count > MAX_TILES || this.tiled + count > MAX_TILES_PAGE || this.share.tiles + count > MAX_TILES_ALL) {
      this.warn('A tiled picture of too many tiles is stretched over its shape')
      return null
    }
    if (![i0, i1, j0, j1].every(Number.isSafeInteger)) return null
    this.tiled += count
    this.share.tiles += count
    const items: DrawItem[] = []
    for (let j = j0; j < j1; j++) {
      for (let i = i0; i < i1; i++) {
        const x = ox + i * tw
        const y = oy + j * th
        const mx = fx && i % 2 !== 0
        const my = fy && j % 2 !== 0
        const item: DrawItem = { t: 'image', image, x: 0, y: 0, w: tw, h: th }
        items.push({ t: 'group', transform: [mx ? -1 : 1, 0, 0, my ? -1 : 1, mx ? x + tw : x, my ? y + th : y], items: [item] })
      }
    }
    return items
  }

  private async shape(el: Extract<SlideEl, { t: 'shape' }>): Promise<DrawItem[]> {
    let { box } = el
    const items: DrawItem[] = []
    const isLine = LINE_GEOMS.has(el.geom)
    // the text first: a shape that grows to its text is drawn at the size it grows to
    let text: DrawItem[] = []
    if (el.text && !el.text.empty) {
      let laid = await this.text(el.text, box.w, box.h, box.flipV, frameOfText(el, box.w, box.h))
      text = laid.items
      // the height whose text rectangle holds the text, laid out again for the rectangle of that height
      let tall = box.h
      for (let i = 0; el.text.autofit === 'shape' && !laid.vertical && i < 8; i++) {
        const next = heightFor(el, box.w, laid.needed)
        if (next === undefined || next <= tall + 1) break
        tall = next
        laid = await this.text(el.text, box.w, tall, box.flipV, frameOfText(el, box.w, tall))
      }
      if (tall > box.h) {
        // the top stays where it is, unless the text is anchored at the bottom (it grows up) or the middle (both ways)
        const grow = tall - box.h
        // (upside down, the side the text begins at is the other one)
        const up = el.text.anchor === 'ctr' ? grow / 2 : (el.text.anchor === 'b') !== !!box.flipV ? grow : 0
        // the centre moves down the shape's own (turned) height by what it grows below its anchored edge
        const d = grow / 2 - up
        const a = ((box.rot ?? 0) * Math.PI) / 180
        const cx = box.x + box.w / 2 - Math.sin(a) * d
        const cy = box.y + box.h / 2 + Math.cos(a) * d
        box = { ...box, x: cx - box.w / 2, y: cy - tall / 2, h: tall }
        text = laid.items
      }
    }
    // the outline flips with the shape; its text is not mirrored (a vertical flip turns it upside down)
    const flip: Matrix = [box.flipH ? -1 : 1, 0, 0, box.flipV ? -1 : 1, box.flipH ? box.w : 0, box.flipV ? box.h : 0]
    const shapeItems: DrawItem[] = []
    // (a custom outline is in the file's own size: grown with the box when it grows to its text)
    const custom = el.path !== undefined && box.h !== el.box.h && el.box.h > 0
    const outlines = shapeParts(el, box.w, box.h)
    const ends = lineEnds(outlines, el)
    for (const own of outlines) {
      const d = parsePath(own.d)
      const p = { ...own, d: custom ? transformPath(d, scale(1, box.h / el.box.h)) : d }
      if (!isLine && el.fill && p.fill !== 'none') for (const item of await this.fill(pathFill(el.fill, p.fill), p.d, { x: 0, y: 0, w: box.w, h: box.h }, 'evenodd')) shapeItems.push(item)
      if (el.stroke && p.stroke !== false) for (const item of strokeItems(p.d, endsOf(el.stroke, own === ends.head, own === ends.tail))) shapeItems.push(item)
    }
    if (shapeItems.length) items.push(box.flipH || box.flipV ? { t: 'group', transform: flip, items: shapeItems } : { t: 'group', items: shapeItems })
    // (a shape of no fill nor outline casts its text's shadow in PowerPoint: not drawn, as text drawn twice would be
    // copied twice out of the PDF)
    const shadow = el.shadow && shapeItems.length ? shadowItem(el.shadow, [items[0]], box) : null
    const glow = shapeItems.length ? this.effects(el.effects, [items[0]], box) : null
    items.push(...text)
    return [{ t: 'group', transform: boxMatrix(box), items: [...(shadow ? [shadow] : []), ...(glow ? [glow] : []), ...items] }]
  }

  private async picture(el: Extract<SlideEl, { t: 'pic' }>): Promise<DrawItem[]> {
    const { box } = el
    const image = el.target ? await this.image(el.target) : null
    const items: DrawItem[] = []
    // the outline the picture is cut to, in the picture's px before its flips (`clip`: as it is placed)
    const flip: Matrix = [box.flipH ? -1 : 1, 0, 0, box.flipV ? -1 : 1, box.flipH ? box.w : 0, box.flipV ? box.h : 0]
    const outline = pictureOutline(el, box.w, box.h)
    const clips = outline ? outline.areas.map((d) => transformPath(parsePath(d), flip)) : [rectPath(0, 0, box.w, box.h)]
    // what lies under a see-through picture is as faint as it is: its shadow is the shadow of what is drawn
    const faded = (item: DrawItem): DrawItem => (el.fx?.alpha === undefined ? item : { t: 'group', opacity: el.fx.alpha, items: [item] })
    if (image) {
      if (!/^image\/(png|jpeg|gif|svg\+xml)$/.test(image.type)) this.warn(`Pictures in ${image.type.replace(/^image\//, '').toUpperCase()} are not drawn in a PDF yet`)
      let x = 0
      let y = 0
      let w = box.w
      let h = box.h
      if (el.crop) {
        const [l, t, r, b] = el.crop
        w = box.w / Math.max(0.01, 1 - l - r)
        h = box.h / Math.max(0.01, 1 - t - b)
        x = -l * w
        y = -t * h
      }
      const shown = el.fx ? await this.recolored(image, el.fx) : image
      let pic: DrawItem = await this.picItem(shown, x, y, w, h)
      // the cropped picture flipped in its frame, as PowerPoint flips it (about the frame's centre, not the picture's)
      if (box.flipH || box.flipV) pic = { t: 'group', transform: flip, items: [pic] }
      // the shadow of its frame; a picture transparent in places casts the shadow of what it shows (not when cropped:
      // the shadow of the whole picture would show past its crop)
      const tint = el.shadow && parseColor(el.shadow.c)
      // (a PNG or GIF says whether it has transparent pixels once it is unpacked)
      const inside = outline?.areas.map((d) => insidePath(parsePath(d), box.w, box.h))
      const cut = inside && { name: JSON.stringify(outline!.areas), inside: (u: number, v: number) => inside.some((f) => f(u, v)) }
      // (unpacked also when cropped: whether it is opaque decides between its frame's shadow and none)
      const cast = el.shadow && tint && tint.a > 0 && !opaque(shown) && /^image\/(png|gif)$/.test(shown.type) ? await this.shadowOf(shown, tint, el.shadow.blur, box.w, box.h, cut) : null
      if (el.shadow && (opaque(shown) || cast === 'opaque')) {
        const frame = shadowItem(el.shadow, clips.map((d): DrawItem => ({ t: 'path', d, fill: { t: 'color', color: BLACK }, rule: 'evenodd' })), box)
        if (frame) items.push(faded(frame))
      } else if (el.shadow && cast && cast !== 'opaque' && !el.crop) {
        items.push(faded({ t: 'group', transform: multiply(flip, shadowMatrix(el.shadow, box)), items: [{ t: 'image', image: cast.image, x: cast.x, y: cast.y, w: cast.w, h: cast.h }] }))
      }
      // (a JPEG is not unpacked to be made gray: a gray laid over it that keeps its lightness takes its colors)
      const gray = el.fx?.gray && shown === image && image.type === 'image/jpeg'
      // once through each area: a clip cannot say the union of several
      const cuts = clips.map((clip): DrawItem => {
        const over: DrawItem[] = gray ? [{ t: 'path', d: clip, fill: { t: 'color', color: { r: 128, g: 128, b: 128, a: 1 } }, rule: 'evenodd', blend: 'color' }] : []
        return { t: 'group', clip, clipRule: 'evenodd', items: [pic, ...over] }
      })
      items.push(faded(cuts.length === 1 ? cuts[0] : { t: 'group', items: cuts }))
    }
    if (el.stroke) {
      // a rectangle's is a CSS outline: around the box, outside it. A shape's runs along it
      const s = el.stroke
      const c = parseColor(s.c)
      if (c) {
        const d = outline ? transformPath(parsePath(outline.line), flip) : rectPath(-s.w / 2, -s.w / 2, box.w + s.w, box.h + s.w)
        items.push(...(isCompound(s.cmpd) ? strokeItems(d, { ...s, head: undefined, tail: undefined }) : [{ t: 'path' as const, d, stroke: { paint: { t: 'color' as const, color: c }, width: s.w } }]))
      }
    }
    const glow = this.effects(el.effects, clips.map((d): DrawItem => ({ t: 'path', d, fill: { t: 'color', color: BLACK }, rule: 'evenodd' })), box)
    return [{ t: 'group', transform: boxMatrix(box), items: glow ? [glow, ...items] : items }]
  }

  /** what a PDF draws of `effects` under `items`: the glow, as a shadow that stays in place and reaches `r` out */
  private effects(effects: Effects | undefined, items: DrawItem[], box: Box): DrawItem | null {
    if (effects?.soft || effects?.inner) this.warnOnce('Soft edges and inner shadows are not drawn in a PDF')
    return effects?.glow ? shadowItem({ c: effects.glow.c, blur: 2 * effects.glow.r, dx: 0, dy: 0 }, items, box) : null
  }

  /** the picture's pixels changed as the viewer's filter changes them: a PNG or GIF can be unpacked to do it */
  private recolored(image: ImageData, fx: PicFx): Promise<ImageData> {
    const steps = pictureSteps(fx)
    if (!steps) return Promise.resolve(image)
    // (a picture with no name of its own gets none: the PDF shares pictures by it)
    const key = image.key && `${image.key}\n${JSON.stringify(steps)}`
    let p = key ? this.share.painted.get(key) : undefined
    if (!p) {
      p = recolorImage(image, steps, key).then((out) => {
        // (a gray JPEG is made so by what is drawn over it)
        if (out === image && !(image.type === 'image/jpeg' && fx.gray && !fx.duotone && fx.biLevel === undefined && !fx.lum && !fx.change)) this.warnOnce('A recolored picture that is not a PNG or GIF is drawn in its own colors in a PDF')
        return out
      })
      if (key) this.share.painted.set(key, p)
    }
    return p
  }

  private async table(el: Extract<SlideEl, { t: 'table' }>): Promise<DrawItem[]> {
    const { cols, rows } = el
    const xs = [0]
    for (const w of cols) xs.push(xs[xs.length - 1] + w)
    const right = (ci: number, n: number) => xs[Math.min(cols.length, ci + Math.max(1, n))] ?? xs[xs.length - 1]
    // (in a right-to-left table the columns are counted from its right)
    const left = (ci: number, n: number) => (el.rtl ? xs[xs.length - 1] - right(ci, n) : (xs[ci] ?? 0))
    // each cell's text laid out first: rows grow to their text, as a table's rows do in the viewer
    const heights = rows.map((r) => r.h)
    const laid = new Map<TCell, { items: DrawItem[]; height: number }>()
    for (let ri = 0; ri < rows.length; ri++) {
      for (let ci = 0; ci < rows[ri].cells.length; ci++) {
        const cell = rows[ri].cells[ci]
        const t = cell.text
        // (vertical text is laid out in the cell as it comes to be: it does not make its row higher)
        if (cell.hidden || !t || t.empty || VERTICAL.has(t.vert ?? '')) continue
        const w = right(ci, cell.colSpan) - (xs[ci] ?? 0)
        const out = await layoutParagraphs(this.opts.fonts, await this.paras(t), Math.max(0, w - t.ins[0] - t.ins[2]), { wrap: t.wrap, spill: !t.wrap, onMissing: (f) => this.missing(f) })
        laid.set(cell, out)
        if (cell.rowSpan <= 1) heights[ri] = Math.max(heights[ri], out.height + t.ins[1] + t.ins[3])
      }
    }
    const ys = [0]
    for (const h of heights) ys.push(ys[ys.length - 1] + h)
    const fills: DrawItem[] = []
    const texts: DrawItem[] = []
    const borders: DrawItem[] = []
    const edge = (s: Stroke | undefined, x0: number, y0: number, x1: number, y1: number) => {
      const c = s && parseColor(s.c)
      if (!s || !c) return
      const d: Seg[] = [{ k: 'M', x: x0, y: y0 }, { k: 'L', x: x1, y: y1 }]
      if (isCompound(s.cmpd)) borders.push(...strokeItems(d, { ...s, w: Math.max(1, s.w), head: undefined, tail: undefined }))
      else borders.push({ t: 'path', d, stroke: { paint: { t: 'color', color: c }, width: Math.max(1, s.w) } })
    }
    for (let ri = 0; ri < rows.length; ri++) {
      for (let ci = 0; ci < rows[ri].cells.length; ci++) {
        const cell = rows[ri].cells[ci]
        if (cell.hidden) continue
        const x = left(ci, cell.colSpan)
        const y = ys[ri]
        const w = right(ci, cell.colSpan) - (xs[ci] ?? 0)
        const h = ys[Math.min(rows.length, ri + Math.max(1, cell.rowSpan))] - y
        if (cell.fill) fills.push(...(await this.fill(cell.fill, rectPath(x, y, w, h), { x, y, w, h })))
        const own = laid.get(cell)
        const t = cell.text
        if (own && t) {
          // (text taller than merged rows starts at their top, as on the slide, and goes out below)
          const free = Math.max(0, h - t.ins[1] - t.ins[3] - own.height)
          texts.push({ t: 'group', transform: translate(x + t.ins[0], y + t.ins[1] + (t.anchor === 'ctr' ? free / 2 : t.anchor === 'b' ? free : 0)), items: own.items })
        }
        else if (t && VERTICAL.has(t.vert ?? '')) texts.push({ t: 'group', transform: translate(x, y), items: (await this.text(t, w, h)).items })
        edge(cell.tlbr, x, y, x + w, y + h)
        edge(cell.bltr, x, y + h, x + w, y)
        edge(cell.bt, x, y, x + w, y)
        edge(cell.bb, x, y + h, x + w, y + h)
        edge(cell.bl, x, y, x, y + h)
        edge(cell.br, x + w, y, x + w, y + h)
      }
    }
    return [{ t: 'group', transform: boxMatrix(el.box), items: [...fills, ...texts, ...borders] }]
  }

  private missed = new Set<string>()
  private warned = new Set<string>()

  private warnOnce(text: string) {
    if (!this.warned.has(text)) this.warn(text)
    this.warned.add(text)
  }

  private missing(font: string) {
    const name = font.replace(/^"([^"]*)".*$/, '$1').split(',')[0].trim()
    if (this.missed.has(name)) return
    this.missed.add(name)
    this.warn(`No font file for ${name}: its text is set in Helvetica`)
  }

  /** what was found for symbol characters, by character and fonts: a list has the same one on every item */
  private symbols = new Map<string, Promise<{ text: string; font: string }>>()

  /** characters of the symbol font `sym` as they can be set in the font list `font`: `texts` and then any declared family asked for what that has not */
  private symbol(text: string, sym: string, font: string, texts: string[], look: { bold?: boolean; italic?: boolean }): Promise<{ text: string; font: string }> {
    const key = [text, sym, font, look.bold ? 'b' : '', look.italic ? 'i' : '', ...texts].join('\0')
    let found = this.symbols.get(key)
    if (!found) {
      const book = this.opts.fonts
      this.symbols.set(key, (found = (async () => {
        const out = await symbolText(book, text, sym, look)
        return { text: out, font: (await servingFont(book, out, font, texts, look)) ?? font }
      })()))
    }
    return found
  }

  /** a picture bullet's picture, where a PDF can draw it (else its `•` is drawn) */
  private async bulletPicture(target: string): Promise<{ image: ImageData; ratio: number } | undefined> {
    const image = await this.image(target)
    if (!image) return undefined
    const b = image.bytes
    const view = new DataView(b.buffer, b.byteOffset, b.byteLength)
    const size =
      image.type === 'image/png' && b.length >= 24 ? { w: view.getUint32(16), h: view.getUint32(20) }
      : image.type === 'image/gif' && b.length >= 10 ? { w: view.getUint16(6, true), h: view.getUint16(8, true) }
      : image.type === 'image/jpeg' ? jpegInfo(b)
      : null
    if (!size?.w || !size.h) {
      this.warnOnce('A picture bullet that is not a PNG, GIF or JPEG is drawn as • in a PDF')
      return undefined
    }
    return { image, ratio: size.w / size.h }
  }

  private async paras(t: TextBody): Promise<ParaSpec[]> {
    const out: ParaSpec[] = []
    for (const p of t.paras) out.push(await this.para(p))
    return out
  }

  private async para(p: TextBody['paras'][number]): Promise<ParaSpec> {
    const font = this.opts.defaultFont ?? '"Calibri", Carlito, sans-serif'
    const style = (r: Omit<TRun, 'text'>): RunStyle => ({
      // (a symbol font after the text's own: for the pictures that have no Unicode character)
      font: r.sym ? `${r.font ?? font}, "${r.sym}"` : (r.font ?? font),
      size: r.sz * PT,
      ...(r.b ? { bold: true } : {}),
      ...(r.i ? { italic: true } : {}),
      color: parseColor(r.color) ?? BLACK,
      ...(r.line && parseColor(r.line.c) ? { outline: { color: parseColor(r.line.c)!, width: r.line.w } } : {}),
      ...(r.hollow ? { hollow: true } : {}),
      ...(r.grad ? { gradient: (box) => gradient(r.grad!, box) as Extract<Paint, { t: 'linear' | 'radial' }> | null } : {}),
      ...(r.u && parseColor(r.uColor) ? { underlineColor: parseColor(r.uColor)! } : {}),
      ...(r.u ? { underline: true } : {}),
      ...(r.u && r.uStyle ? ((x) => ({ ...(x.style === 'solid' ? {} : { underlineStyle: x.style }), ...(x.heavy ? { underlineHeavy: true } : {}) }))(underlineOf(r.uStyle)) : {}),
      ...(r.spc ? { spacing: r.spc * PT } : {}),
      ...(r.strike ? { strike: true } : {}),
      ...(r.baseline ? { baseline: r.baseline } : {}),
      ...(r.caps ? { caps: true } : {}),
      ...(openHref(r.href) ? { href: openHref(r.href)! } : {}),
      ...(r.jump !== undefined ? { dest: { page: r.jump } } : {}),
      ...(parseColor(r.hl) ? { highlight: parseColor(r.hl)! } : {}),
    })
    const runs: ParaSpec['runs'] = []
    for (const r of p.runs) {
      const st = style(r)
      const set = (text: string, style: RunStyle) => {
        if (!r.smallCaps) return void runs.push({ text, style, ...(r.br ? { br: true } : {}) })
        // small capitals: what is typed small is drawn as capitals made smaller, on a line as high as the run's
        for (const t of text.match(/\p{Ll}+|\P{Ll}+/gu) ?? ['']) runs.push(/\p{Ll}/u.test(t) ? { text: t.toUpperCase(), style: { ...style, size: style.size * 0.75, lineSize: style.size } } : { text: t, style })
      }
      // (typed letters of a symbol font as its codes: then they are drawn as those are)
      const own = r.symText && r.sym ? symbolTyped(r.text, r.sym) : r.text
      if (r.br || !r.sym || !SYMBOLS.test(own)) {
        set(r.br ? '' : own, st)
        continue
      }
      // (each symbol by itself, as one may be in the font's file and the next not: those alike are set together)
      let text = ''
      let font = st.font
      for (const t of own.split(SYMBOLS)) {
        const x = SYMBOLS.test(t) ? await this.symbol(t, r.sym, st.font, [], st) : { text: t, font: st.font }
        if (x.font !== font && x.text) {
          if (text) set(text, { ...st, font })
          text = ''
          font = x.font
        }
        text += x.text
      }
      if (text) set(text, { ...st, font })
    }
    const { bullet } = p
    let mark = bullet && { text: bullet.text, font: bullet.font ?? p.runs[0]?.font ?? font }
    // (its codes are read as what they show as already)
    const sym = symbolFontOf(bullet?.font)
    // (a number in digits of its own, where no font has them: in plain ones)
    if (mark && p.auto && /[^\x00-\xff]/.test(mark.text)) {
      const set = await this.opts.fonts.measure({ text: mark.text, font: mark.font, size: 12, weight: 400, italic: false })
      if (set.pieces.some((x) => !x.font)) mark = { ...mark, text: plainNumber(mark.text) }
    }
    if (mark && sym) mark = await this.symbol(mark.text, sym, mark.font, [...new Set([p.runs[0]?.font, font])].filter((f): f is string => !!f), {})
    const picture = bullet?.img ? await this.bulletPicture(bullet.img) : undefined
    return {
      runs,
      // (PowerPoint's stops are counted from the text box's left, a tab without them goes to the next inch)
      tabDef: p.tabDef ?? 96,
      ...(p.tabs ? { tabs: p.tabs } : {}),
      align: p.algn,
      ...(p.rtl ? { rtl: true } : {}),
      marL: p.marL,
      indent: p.indent,
      ...(p.lnPx ? { linePx: p.lnPx } : { lineMult: (p.lnPct ?? 1) * 1.2 }),
      before: p.spcBef,
      after: p.spcAft,
      ...(bullet && mark ? { bullet: { text: mark.text, style: { font: mark.font, size: bullet.sz * PT, color: parseColor(bullet.color) ?? parseColor(p.runs[0]?.color) ?? BLACK }, ...(picture ? { picture } : {}) } } : {}),
      emptySize: p.endSz * PT,
    }
  }

  /**
   * A shape's text in its box (box-local px): insets, columns, vertical anchor, vertical text turned, text that shrinks
   * to fit (`normAutofit`). `needed`: the box height the text takes (its insets too), for a shape that grows to it.
   */
  private async text(t: TextBody, w: number, h: number, upended?: boolean, frame?: Margins): Promise<{ items: DrawItem[]; needed: number; vertical: boolean }> {
    if (t.empty) return { items: [], needed: 0, vertical: false }
    const vertical = VERTICAL.has(t.vert ?? '')
    // the text rectangle is the outline's: its sides are turned into those of text that is laid out turned
    let [rl, rt, rr, rb] = frame ?? [0, 0, 0, 0]
    if (vertical) [rl, rt, rr, rb] = t.vert === 'vert270' ? [rb, rl, rt, rr] : [rt, rr, rb, rl]
    const [l, top, r, b] = [t.ins[0] + rl, t.ins[1] + rt, t.ins[2] + rr, t.ins[3] + rb]
    // vertical text is laid out across the box's height, then turned
    const bw = vertical ? h : w
    const bh = vertical ? w : h
    const room = bh - top - b
    const cols = t.cols && t.cols.n > 1 ? t.cols : undefined
    const colW = cols ? Math.max(0, (bw - l - r - (cols.n - 1) * cols.spc) / cols.n) : Math.max(0, bw - l - r)
    const paras = await this.paras(t)
    const lay = async (k: number, reduce: number) => ({ ...(await layoutParagraphs(this.opts.fonts, paras.map((p) => scaled(p, k, reduce)), colW, { wrap: t.wrap, spill: !t.wrap, onMissing: (f) => this.missing(f) })), scale: [k, reduce] as const })
    const flow = (out: LaidOut) => (cols ? columns(out, cols.n, colW + cols.spc, room) : { items: out.items, height: out.height })
    // text fits when its lines are no lower than the box, and (not wrapped) no wider
    // (a word or a glyph wider than its line overflows it even when lines wrap)
    const fits = (o: LaidOut, f: { height: number }) => f.height <= room + 1 && o.width <= colW + 1
    let out = await lay(1, 0)
    let laid = flow(out)
    if (t.autofit === 'norm' && !fits(out, laid) && room > 0 && colW > 0) {
      // as PowerPoint shrinks text: lines closer first (by up to a fifth), then the text smaller, as little as fits
      for (const reduce of [0.1, 0.2]) {
        out = await lay(1, reduce)
        laid = flow(out)
        if (fits(out, laid)) break
      }
      if (!fits(out, laid)) {
        // the largest scale that fits, down to 1/64 (text that does not fit even then is left at it)
        let lo = 1 / 64
        let hi = 1
        let best: { out: typeof out; laid: { items: DrawItem[]; height: number } } | null = null
        const floor = await lay(lo, 0.2)
        const floorLaid = flow(floor)
        if (!fits(floor, floorLaid)) best = { out: floor, laid: floorLaid }
        else {
          best = { out: floor, laid: floorLaid }
          for (let k = 0; k < 10; k++) {
            const mid = (lo + hi) / 2
            const o = await lay(mid, 0.2)
            const f = flow(o)
            if (fits(o, f)) (best = { out: o, laid: f }), (lo = mid)
            else hi = mid
          }
        }
        out = best.out
        laid = best.laid
      }
    }
    // the block as wide as its widest line, in the middle: laid out again at that width, so that each paragraph is
    // aligned inside the block
    let dx = 0
    if (t.anchorCtr && !vertical && !cols && out.width > 0 && out.width < colW) {
      const block = Math.ceil(out.width * 100) / 100 + 0.02
      const k = out.scale
      out = { ...(await layoutParagraphs(this.opts.fonts, paras.map((p) => scaled(p, k[0], k[1])), block, { wrap: t.wrap, spill: !t.wrap, onMissing: (f) => this.missing(f) })), scale: k }
      laid = flow(out)
      dx = (colW - block) / 2
    }
    const dy = t.anchor === 'ctr' ? (room - laid.height) / 2 : t.anchor === 'b' ? room - laid.height : 0
    let m: Matrix = translate(l + dx, top + dy)
    if (vertical) m = multiply(m, t.vert === 'vert270' ? [0, -1, 1, 0, 0, h] : [0, 1, -1, 0, w, 0])
    const turn = (t.rot ?? 0) + (upended ? 180 : 0)
    if (turn % 360) m = multiply(m, rotate(turn, w / 2, h / 2))
    return { items: [{ t: 'group', transform: m, items: laid.items }], needed: laid.height + t.ins[1] + t.ins[3], vertical }
  }
}

/** a line's ends on the paths that have them */
const endsOf = (s: Stroke, head: boolean, tail: boolean): Stroke => (head && tail ? s : { ...s, head: head ? s.head : undefined, tail: tail ? s.tail : undefined })

async function recolorImage(image: ImageData, steps: PictureSteps, key: string | undefined): Promise<ImageData> {
  const kind = sniffImage(image.bytes)
  if (kind !== 'png' && kind !== 'gif') return image
  let px
  try {
    px = kind === 'png' ? await decodePng(image.bytes) : decodeGif(image.bytes)
  } catch {
    return image
  }
  // rows of red, green, blue and alpha, each after the byte that says it is not filtered
  const rows = new Uint8Array(px.h * (1 + px.w * 4))
  for (let y = 0; y < px.h; y++) {
    const line = rows.subarray(y * (1 + px.w * 4) + 1, (y + 1) * (1 + px.w * 4))
    for (let x = 0; x < px.w; x++) {
      const i = y * px.w + x
      for (let k = 0; k < 3; k++) line[x * 4 + k] = px.color[i * px.channels + (px.channels === 1 ? 0 : k)]
      line[x * 4 + 3] = px.alpha ? px.alpha[i] : 255
    }
    paintPixels(line, steps)
  }
  // (pixels made see-through: it is no longer a picture that covers what is behind it)
  return { bytes: await png(px.w, px.h, rows), type: 'image/png', ...(key ? { key } : {}) }
}

/**
 * Whether (u, v), 0-1 across and down a w × h box, is inside `d` (even-odd). The crossings of a row are worked out
 * once: a shadow asks every pixel of the rows.
 */
export function insidePath(d: Seg[], w: number, h: number): (u: number, v: number) => boolean {
  // the outline as straight edges, curves in eight pieces
  const edges: [number, number, number, number][] = []
  let x = 0
  let y = 0
  let sx = 0
  let sy = 0
  const to = (nx: number, ny: number) => {
    edges.push([x, y, nx, ny])
    x = nx
    y = ny
  }
  // (filling closes an outline left open)
  for (const s of d) {
    if (s.k === 'Z') to(sx, sy)
    else if (s.k === 'M') to(sx, sy), (x = sx = s.x), (y = sy = s.y)
    else if (s.k === 'L') to(s.x, s.y)
    else if (s.k === 'C') {
      const x0 = x
      const y0 = y
      for (let i = 1; i <= 8; i++) {
        const t = i / 8
        const m = 1 - t
        to(m * m * m * x0 + 3 * m * m * t * s.x1 + 3 * m * t * t * s.x2 + t * t * t * s.x, m * m * m * y0 + 3 * m * m * t * s.y1 + 3 * m * t * t * s.y2 + t * t * t * s.y)
      }
    }
  }
  to(sx, sy)
  const rows = new Map<number, number[]>()
  return (u, v) => {
    let at = rows.get(v)
    if (!at) {
      const py = v * h
      at = []
      for (const [x0, y0, x1, y1] of edges) if (y0 > py !== y1 > py) at.push(x0 + ((py - y0) / (y1 - y0)) * (x1 - x0))
      at.sort((a, b) => a - b)
      rows.set(v, at)
    }
    // the crossings left of the point
    let lo = 0
    let hi = at.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (at[mid] < u * w) lo = mid + 1
      else hi = mid
    }
    return lo % 2 === 1
  }
}

/** box-local px to slide px: the box's place, turned about its centre */
function boxMatrix(b: Box): Matrix {
  let m: Matrix = IDENTITY
  if (b.rot) m = rotate(b.rot, b.w / 2, b.h / 2)
  return multiply(m, translate(b.x, b.y))
}

/** `linear-gradient(Adeg, c p%, …)` / `radial-gradient(circle at X% Y%, …)` as the engine writes them, over `box` as CSS spans them */
export function gradient(css: string, box: { x: number; y: number; w: number; h: number }): Paint | null {
  const stops = gradStops(css)
  if (!stops.length) return null
  const cx = box.x + box.w / 2
  const cy = box.y + box.h / 2
  if (/^radial/i.test(css)) {
    // the centre where it says (else the middle), out to the farthest corner
    const at = /circle at (-?[\d.e+]+)% (-?[\d.e+]+)%/i.exec(css)
    const x = box.x + (box.w * Number(at?.[1] ?? 50)) / 100
    const y = box.y + (box.h * Number(at?.[2] ?? 50)) / 100
    const r = Math.hypot(Math.max(Math.abs(x - box.x), Math.abs(box.x + box.w - x)), Math.max(Math.abs(y - box.y), Math.abs(box.y + box.h - y)))
    return { t: 'radial', cx: x, cy: y, r, fx: x, fy: y, stops }
  }
  const deg = Number(/(-?[\d.]+)deg/.exec(css)?.[1] ?? 180)
  const a = (deg * Math.PI) / 180
  // CSS: 0deg points up, 90deg right; the line is as long as the box is across in that direction
  const dx = Math.sin(a)
  const dy = -Math.cos(a)
  const half = (Math.abs(box.w * dx) + Math.abs(box.h * dy)) / 2
  return { t: 'linear', x0: cx - dx * half, y0: cy - dy * half, x1: cx + dx * half, y1: cy + dy * half, stops }
}

/** a line's dash pattern as the model writes it ("4 3", px) */
const dashOf = (s: string | undefined) => (s ? s.split(/[\s,]+/).map(Number).filter((v) => Number.isFinite(v) && v >= 0) : undefined)

/** a shape's outline, with its line ends: the line stops short of a head that ends in a point, as PowerPoint's does */
function strokeItems(d: Seg[], s: Stroke): DrawItem[] {
  const c = parseColor(s.c)
  if (!c) return []
  const stroke: StrokeStyle = { paint: { t: 'color', color: c }, width: s.w, join: 'round' }
  const dash = dashOf(s.dash)
  if (dash?.length && dash.some((v) => v > 0)) stroke.dash = dash
  const ends: DrawItem[] = []
  let line = d
  // the head on the start of the first subpath, the tail on the end of the last, where they are open (./geometry.ts)
  const subs = s.head || s.tail ? subpaths(d).map((x) => ({ closed: x.closed, segs: x.segs.map((p) => ({ ...p })) })) : []
  if (subs.length) {
    line = subs.flatMap((x) => x.segs)
    const end = (kind: string, wSize: EndSize | undefined, lSize: EndSize | undefined, at: Exclude<Seg, { k: 'Z' }>, from: { x: number; y: number }, back: (dx: number, dy: number) => void) => {
      const len = Math.hypot(at.x - from.x, at.y - from.y)
      if (!len) return
      const ux = (at.x - from.x) / len
      const uy = (at.y - from.y) / len
      const shape = lineEnd(kind, at.x, at.y, ux, uy, s.w, wSize, lSize)
      if (!shape) return
      if (shape.open) ends.push({ t: 'path', d: shape.d, stroke: { paint: { t: 'color', color: c }, width: s.w, join: 'miter', cap: 'butt' } })
      else ends.push({ t: 'path', d: shape.d, fill: { t: 'color', color: c } })
      // the line ends under the head, not past its point (no further than half the segment)
      const cut = Math.min(shape.inset, len / 2)
      if (cut > 0) back(-ux * cut, -uy * cut)
    }
    const tail = subs[subs.length - 1]
    if (s.tail && !tail.closed) {
      const segs = tail.segs as Exclude<Seg, { k: 'Z' }>[]
      const last = segs[segs.length - 1]
      const before = last.k === 'C' ? { x: last.x2, y: last.y2 } : segs[segs.length - 2]
      end(s.tail, s.tailW, s.tailLen, last, before, (dx, dy) => {
        last.x += dx
        last.y += dy
        if (last.k === 'C') (last.x2 += dx), (last.y2 += dy)
      })
    }
    if (s.head && !subs[0].closed) {
      const segs = subs[0].segs as Exclude<Seg, { k: 'Z' }>[]
      const first = segs[0]
      const second = segs[1].k === 'C' ? { x: segs[1].x1, y: segs[1].y1 } : segs[1]
      end(s.head, s.headW, s.headLen, first, second, (dx, dy) => {
        first.x += dx
        first.y += dy
        const nx = segs[1]
        if (nx.k === 'C') (nx.x1 += dx), (nx.y1 += dy)
      })
    }
  }
  if (!isCompound(s.cmpd)) return [{ t: 'path', d: line, stroke }, ...ends]
  return [...compoundLines(line, s.w, s.cmpd!).map((l): DrawItem => ({ t: 'path', d: l.d, stroke: { ...stroke, width: l.w } })), ...ends]
}

const END_SIZE: Record<EndSize, number> = { sm: 2, med: 3, lg: 5 }

/**
 * A line end at (x, y) pointing along (ux, uy), sized as PowerPoint sizes them (2, 3 or 5 times the line's width, a
 * width under 2 pt counted as 2 pt): its outline, whether it is stroked (an open arrow), and how far the line stops
 * short of its end under it
 */
export function lineEnd(kind: string, x: number, y: number, ux: number, uy: number, lineW: number, w?: EndSize, len?: EndSize): { d: Seg[]; open?: boolean; inset: number } | null {
  const base = Math.max(lineW, 8 / 3)
  const hw = (base * END_SIZE[w ?? 'med']) / 2
  const l = base * END_SIZE[len ?? 'med']
  // along the line (a) and across it (b) from the end
  const p = (a: number, b: number) => ({ x: x + ux * a - uy * b, y: y + uy * a + ux * b })
  const poly = (...q: { x: number; y: number }[]): Seg[] => [{ k: 'M', ...q[0] }, ...q.slice(1).map((v) => ({ k: 'L' as const, ...v })), { k: 'Z' }]
  switch (kind) {
    case 'triangle':
      return { d: poly(p(0, 0), p(-l, hw), p(-l, -hw)), inset: l * 0.9 }
    case 'stealth':
      return { d: poly(p(0, 0), p(-l, hw), p(-l * 0.6, 0), p(-l, -hw)), inset: l * 0.55 }
    case 'diamond':
      return { d: poly(p(l / 2, 0), p(0, hw), p(-l / 2, 0), p(0, -hw)), inset: 0 }
    case 'oval': {
      // an ellipse about the end, turned along the line
      const k = 0.5523
      const a = l / 2
      const pt = [p(a, 0), p(a, k * hw), p(k * a, hw), p(0, hw), p(-k * a, hw), p(-a, k * hw), p(-a, 0), p(-a, -k * hw), p(-k * a, -hw), p(0, -hw), p(k * a, -hw), p(a, -k * hw)]
      const d: Seg[] = [{ k: 'M', ...pt[0] }]
      for (let i = 0; i < 4; i++) {
        const [c1, c2, e] = [pt[i * 3 + 1], pt[i * 3 + 2], pt[(i * 3 + 3) % 12]]
        d.push({ k: 'C', x1: c1.x, y1: c1.y, x2: c2.x, y2: c2.y, x: e.x, y: e.y })
      }
      d.push({ k: 'Z' })
      return { d, inset: 0 }
    }
    case 'arrow':
      return { d: [{ k: 'M', ...p(-l, hw) }, { k: 'L', ...p(0, 0) }, { k: 'L', ...p(-l, -hw) }], open: true, inset: lineW / 2 }
    default:
      return null
  }
}

/** the paragraph's text `scale` times as large, its lines `reduce` closer (text shrunk to fit its shape) */
function scaled(p: ParaSpec, k: number, reduce: number): ParaSpec {
  if (k === 1 && !reduce) return p
  const run = (st: RunStyle): RunStyle => ({ ...st, size: st.size * k, ...(st.lineSize ? { lineSize: st.lineSize * k } : {}) })
  return {
    ...p,
    runs: p.runs.map((r) => ({ ...r, style: run(r.style) })),
    ...(p.bullet ? { bullet: { ...p.bullet, style: run(p.bullet.style) } } : {}),
    ...(p.linePx !== undefined ? { linePx: p.linePx * k * (1 - reduce) } : { lineMult: (p.lineMult ?? 1.2) * (1 - reduce) }),
    before: p.before * k,
    after: p.after * k,
    emptySize: p.emptySize * k,
  }
}

/**
 * Lines flowed into `n` columns `step` px apart, each as high as the box's `room`, or as much higher as the text needs
 * to fit in them (as `fitColumns` does on the screen): a line goes to the next column when it would end below the
 * column, unless it is the column's first
 */
function columns(out: LaidOut, n: number, step: number, room: number): { items: DrawItem[]; height: number } {
  const lines = out.lines ?? []
  if (!lines.length) return { items: out.items, height: out.height }
  /** the lines of each column when columns are `tall`, and the height of the highest */
  const flow = (tall: number) => {
    const at: { col: number; top: number }[] = []
    let col = 0
    // (the first column from the text's top: the first paragraph's space before stays)
    let top = 0
    let height = 0
    for (let i = 0; i < lines.length; i++) {
      const ln = lines[i]
      if (col < n - 1 && i > 0 && ln.bottom - top > tall + 0.5 && lines[i - 1].top >= top) {
        col++
        top = ln.top
      }
      at.push({ col, top })
      height = Math.max(height, ln.bottom - top)
    }
    // (the last paragraph's space after is the last column's)
    return { at, height: Math.max(height, out.height - top) }
  }
  let laid = flow(room)
  if (laid.height > room + 0.5) {
    // the least height they all fit in: the whole text's does
    let lo = Math.max(0, room)
    let hi = out.height
    while (hi - lo > 0.5) {
      const mid = (lo + hi) / 2
      if (flow(mid).height <= mid + 0.5) hi = mid
      else lo = mid
    }
    laid = flow(hi)
  }
  const items: DrawItem[] = []
  laid.at.forEach(({ col, top }, i) => {
    const part = out.items.slice(lines[i].start, lines[i].end)
    if (part.length) items.push({ t: 'group', transform: translate(col * step, -top), items: part })
  })
  return { items, height: laid.height }
}


/** tiles of a tiled picture past which it is stretched */
const MAX_TILES = 4096
/** the same for all the tiled pictures of a slide together, and of all the slides of one export (`SlideShare`) */
const MAX_TILES_PAGE = 4 * MAX_TILES
const MAX_TILES_ALL = 64 * MAX_TILES

/**
 * An outer shadow behind `items` (box-local): their shape in the shadow's color, moved and scaled as the file says,
 * its blur drawn as rings that fade outwards (a PDF has no blur), the whole made as transparent as the color
 */
function shadowItem(sh: Shadow, items: DrawItem[], box: Box): DrawItem | null {
  const c = parseColor(sh.c)
  if (!c || c.a <= 0 || !items.length) return null
  const solid: Rgba = { ...c, a: 1 }
  const shape = silhouette(items, solid)
  if (!shape.length) return null
  const out: DrawItem[] = []
  if (sh.blur > 0.5) {
    const steps = Math.max(2, Math.min(8, Math.round(sh.blur / 2)))
    // the k-th ring from the outside makes k / (steps + 1) of the color where the rings lie over one another
    let prev = 0
    for (let k = 1; k <= steps; k++) {
      const want = k / (steps + 1)
      const a = 1 - (1 - want) / (1 - prev)
      prev = want
      const spread = (sh.blur / 2) * (1 - (k - 1) / steps)
      out.push(...rings(shape, { ...solid, a }, spread))
    }
  }
  out.push(...shape)
  return { t: 'group', transform: shadowMatrix(sh, box), ...(c.a < 1 ? { opacity: c.a } : {}), items: out }
}

/** where a shadow is drawn, in its box's space: scaled about the point `algn` names, then moved */
function shadowMatrix(sh: Shadow, box: Box): Matrix {
  const [ax, ay] = ALIGN[sh.algn ?? 'b'] ?? [0.5, 1]
  const px = ax * box.w
  const py = ay * box.h
  let m: Matrix = IDENTITY
  if ((sh.sx ?? 1) !== 1 || (sh.sy ?? 1) !== 1) m = multiply(multiply(translate(-px, -py), scale(sh.sx ?? 1, sh.sy ?? 1)), translate(px, py))
  return multiply(m, translate(sh.dx, sh.dy))
}

/** how opaque a paint is: a gradient as its most opaque stop */
const alphaOf = (p: Paint) => (p.t === 'color' ? p.color.a : Math.max(0, ...p.stops.map((s) => s.color.a)))

/**
 * what `items` cover, in one color, each part as transparent as it is (one that cannot be seen casts nothing):
 * pictures as their boxes, links left out
 */
function silhouette(items: DrawItem[], c: Rgba): DrawItem[] {
  const out: DrawItem[] = []
  const as = (a: number) => ({ t: 'color' as const, color: { ...c, a: c.a * a } })
  for (const it of items) {
    if (it.t === 'path') {
      const fill = it.fill && alphaOf(it.fill) > 0 ? as(alphaOf(it.fill)) : undefined
      const stroke = it.stroke && it.stroke.width > 0 && alphaOf(it.stroke.paint) > 0 ? { ...it.stroke, paint: as(alphaOf(it.stroke.paint)) } : undefined
      if (fill || stroke) out.push({ t: 'path', d: it.d, ...(fill ? { fill } : {}), ...(it.rule ? { rule: it.rule } : {}), ...(stroke ? { stroke } : {}) })
    } else if (it.t === 'text') {
      if (it.fill.a > 0) out.push({ ...it, fill: { ...c, a: c.a * it.fill.a } })
    } else if (it.t === 'image') out.push({ t: 'path', d: rectPath(it.x, it.y, it.w, it.h), fill: as(it.opacity ?? 1) })
    else if (it.t === 'group') {
      const inner = silhouette(it.items, c)
      if (!inner.length) continue
      // what a clip shows (a picture fill) casts its clip's shape: a path, which the blur's rings can grow past
      if (it.clip) out.push({ t: 'group', ...(it.transform ? { transform: it.transform } : {}), items: [{ t: 'path', d: it.clip, fill: { t: 'color', color: c }, ...(it.clipRule ? { rule: it.clipRule } : {}) }] })
      // (a see-through picture fill casts as faint a shadow as it is drawn)
      else out.push({ ...it, items: inner })
    }
  }
  return out
}

/** the paths of a silhouette grown by `spread` px all round (a stroke as wide on both sides), in `c` */
function rings(items: DrawItem[], c: Rgba, spread: number): DrawItem[] {
  const out: DrawItem[] = []
  for (const it of items) {
    if (it.t === 'path') {
      // (as transparent as the part of the silhouette it grows)
      const k = { ...c, a: c.a * Math.max(it.fill ? alphaOf(it.fill) : 0, it.stroke ? alphaOf(it.stroke.paint) : 0) }
      out.push({ t: 'path', d: it.d, ...(it.fill ? { fill: { t: 'color', color: k } } : {}), ...(it.rule ? { rule: it.rule } : {}), stroke: { paint: { t: 'color', color: k }, width: (it.stroke?.width ?? 0) + 2 * spread, join: 'round', cap: 'round', ...(it.stroke?.dash && !it.fill ? { dash: it.stroke.dash } : {}) } })
    }
    else if (it.t === 'group') {
      const inner = rings(it.items, c, spread)
      if (inner.length) out.push({ ...it, items: inner })
    }
  }
  return out
}

/** a picture with no transparent pixels: a JPEG, a PNG of no alpha channel and no transparent color */
function opaque(img: ImageData): boolean {
  const b = img.bytes
  const kind = sniffImage(b)
  if (kind === 'jpeg') return true
  if (kind !== 'png' || b.length < 33) return false
  const type = b[25]
  if (type === 4 || type === 6) return false
  // a transparent color (tRNS) before the pixels
  for (let at = 8; at + 8 <= b.length; ) {
    const len = ((b[at] << 24) | (b[at + 1] << 16) | (b[at + 2] << 8) | b[at + 3]) >>> 0
    const name = String.fromCharCode(b[at + 4], b[at + 5], b[at + 6], b[at + 7])
    if (name === 'tRNS') return false
    if (name === 'IDAT' || name === 'IEND') return true
    at += 12 + len
  }
  return true
}

export interface NotesPageOptions {
  fonts: FontBook
  /** the page's size, px (default 720 × 960) */
  w?: number
  h?: number
  /** the font of the notes (default Calibri, as the slides') */
  defaultFont?: string
  onWarning?: (text: string) => void
}

/**
 * A notes page, as PowerPoint prints one: the slide's page made smaller at the top, framed, and the slide's notes under
 * it in 12 pt.
 */
export async function notesPage(slide: Page, notes: string | undefined, opts: NotesPageOptions): Promise<Page> {
  const W = opts.w ?? 720
  const H = opts.h ?? 960
  // the places of PowerPoint's own notes master: the slide in the top third, the notes below it
  const img = { x: W * 0.1, y: H * 0.075, w: W * 0.8, h: H * 0.375 }
  const body = { x: W * 0.1, y: H * 0.475, w: W * 0.8, h: H * 0.45 }
  const k = Math.min(img.w / slide.w, img.h / slide.h)
  const sw = slide.w * k
  const sh = slide.h * k
  const sx = img.x + (img.w - sw) / 2
  const sy = img.y + (img.h - sh) / 2
  const items: DrawItem[] = [
    { t: 'path', d: rectPath(0, 0, W, H), fill: { t: 'color', color: WHITE } },
    // (links of the slide are left out: they would lead off a picture of it)
    { t: 'group', transform: multiply(scale(k), translate(sx, sy)), clip: rectPath(0, 0, slide.w, slide.h), items: withoutLinks(slide.items) },
    { t: 'path', d: rectPath(sx, sy, sw, sh), stroke: { paint: { t: 'color', color: BLACK }, width: 0.75 } },
  ]
  if (notes?.trim()) {
    const font = opts.defaultFont ?? '"Calibri", Carlito, sans-serif'
    const missed = new Set<string>()
    const style: RunStyle = { font, size: 12 * PT, color: BLACK }
    const paras: ParaSpec[] = notes.split(/\r\n|\r|\n/).map((line) => ({ runs: [{ text: line, style }], align: 'left', marL: 0, indent: 0, before: 0, after: 0, emptySize: 12 * PT }))
    const lay = (k: number) =>
      layoutParagraphs(opts.fonts, paras.map((p) => scaled(p, k, 0)), body.w, {
        onMissing: (f) => {
          const name = f.replace(/^"([^"]*)".*$/, '$1').split(',')[0].trim()
          if (!missed.has(name)) missed.add(name), opts.onWarning?.(`No font file for ${name}: its text is set in Helvetica`)
        },
      })
    // notes longer than their place are made smaller until they fit (down to an eighth: past it, they are cut off)
    let out = await lay(1)
    if (out.height > body.h) {
      let lo = 1 / 8
      let hi = 1
      out = await lay(lo)
      if (out.height <= body.h) {
        for (let k = 0; k < 8; k++) {
          const mid = (lo + hi) / 2
          const o = await lay(mid)
          if (o.height <= body.h) (out = o), (lo = mid)
          else hi = mid
        }
      }
    }
    items.push({ t: 'group', transform: translate(body.x, body.y), ...(out.height > body.h ? { clip: rectPath(0, 0, body.w, body.h) } : {}), items: out.items })
  }
  return { w: W, h: H, items, ...(slide.title ? { title: slide.title } : {}) }
}

function withoutLinks(items: DrawItem[]): DrawItem[] {
  const out: DrawItem[] = []
  for (const it of items) {
    if (it.t === 'link') continue
    out.push(it.t === 'group' ? { ...it, items: withoutLinks(it.items) } : it)
  }
  return out
}

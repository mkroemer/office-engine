/**
 * OfficeArt shapes of a PowerPoint drawing → PresentationML shapes: groups (their child coordinate space kept),
 * preset and freeform geometry, fills (solid, gradient, picture), lines, pictures, placeholders, text bodies,
 * click actions. Positions are master units (576 per inch) or a group's child units, scaled to EMU alike.
 */
import type { Part } from '../../ooxml'
import { escAttr, escText } from '../../raw'
import type { PptDocument, SlideRef } from './document'
import { geomXml, isLineType } from '../art/geometry'
import { anchorAttrs, blipXml, fillXml, lineExplicit, lineXml, rotationOf, solid, srcRectXml, srgb, turned, xfrmXml } from '../art/paint'
import { P, Props, readFopt, shapeColors, type Prop } from '../art/props'
import type { BlipStore } from './escher'
import { emu, paragraphsXml, type TextEnv } from './paragraphs'
import { Rec, RT } from './records'
import { ppt9, readStyle9, readText, type TextBlock } from './text'

const MAX_DEPTH = 32

export interface ShapeInfo {
  sp: Rec
  spid: number
  /** shape type (MSOSPT) */
  spt: number
  /** FSP flags: 1 group, 2 child, 4 patriarch, 8 deleted, 0x10 OLE, 0x40 flipH, 0x80 flipV, 0x400 background */
  flags: number
  props: Props
  /** left, top, right, bottom (child anchor in groups, else the client anchor) */
  anchor?: [number, number, number, number]
  clientData?: Rec
  textbox?: Rec
  /** OEPlaceholderAtom: placement id and placeholder type */
  ph?: { pos: number; type: number }
}

/** reads a shape container (the master shapes table resolves hspMaster: properties it does not set) */
export function shapeInfo(sp: Rec, masters?: Map<number, Props>, child = false): ShapeInfo {
  const fsp = sp.kid(RT.FSP)
  const own = new Map<number, Prop>()
  for (const r of sp.kids()) if (r.type === RT.FOPT || r.type === RT.SecondaryFOPT || r.type === RT.TertiaryFOPT) readFopt(r, own)
  const hsp = own.get(P.hspMaster)?.value
  const props = new Props(own, hsp !== undefined ? masters?.get(hsp) : undefined)
  const ca = sp.kid(RT.ChildAnchor)
  const cl = sp.kid(RT.ClientAnchor)
  let anchor: ShapeInfo['anchor']
  if (ca && (child || !cl)) anchor = [ca.i32(0), ca.i32(4), ca.i32(8), ca.i32(12)]
  else if (cl) anchor = cl.len >= 16 ? [cl.i32(4), cl.i32(0), cl.i32(8), cl.i32(12)] : [cl.i16(2), cl.i16(0), cl.i16(4), cl.i16(6)]
  else if (ca) anchor = [ca.i32(0), ca.i32(4), ca.i32(8), ca.i32(12)]
  const clientData = sp.kid(RT.ClientData)
  const pa = clientData?.kid(RT.OEPlaceholderAtom)
  return {
    sp,
    spid: fsp?.u32(0) ?? 0,
    spt: fsp?.inst ?? 0,
    flags: fsp?.u32(4) ?? 0,
    props,
    anchor,
    clientData,
    textbox: sp.kid(RT.ClientTextbox),
    ph: pa ? { pos: pa.i32(0), type: pa.u8(4) } : undefined,
  }
}

/** the text of a WordArt shape (it is not in a text block) */
export const wordArtText = (s: ShapeInfo) => (s.spt >= 136 && s.spt <= 175 ? s.props.str(P.gtextUNICODE) : undefined)

/** every shape container of a drawing (groups included), depth-first */
export function allShapes(dg: Rec | undefined, out: Rec[] = [], depth = 0): Rec[] {
  if (!dg || depth > MAX_DEPTH) return out
  for (const k of dg.kids()) {
    if (k.type === RT.SpContainer) out.push(k)
    else if (k.type === RT.SpgrContainer || k.type === RT.DgContainer) allShapes(k, out, depth + 1)
  }
  return out
}

/** the OfficeArtDgContainer of a slide, master or notes container */
export const drawingOf = (rec: Rec | undefined) => rec?.kid(RT.PPDrawing)?.kid(RT.DgContainer)

/** PresentationML placeholder of an OEPlaceholderAtom type: [type (none = object), idx from the placement id] */
const PH: Record<number, [string | undefined, 'pos' | number | undefined]> = {
  1: ['title', undefined], 2: ['body', 1], 3: ['ctrTitle', undefined], 4: ['subTitle', 1], 5: ['sldImg', undefined], 6: ['body', 1],
  7: ['dt', 10], 8: ['sldNum', 12], 9: ['ftr', 11], 10: ['hdr', 13], 11: ['sldImg', undefined], 12: ['body', 1],
  13: ['title', undefined], 14: ['body', 'pos'], 15: ['ctrTitle', undefined], 16: ['subTitle', 'pos'], 17: ['title', undefined],
  18: ['body', 'pos'], 19: [undefined, 'pos'], 20: ['chart', 'pos'], 21: ['tbl', 'pos'], 22: ['clipArt', 'pos'], 23: ['dgm', 'pos'],
  24: ['media', 'pos'], 25: [undefined, 'pos'], 26: ['pic', 'pos'],
}

/** the p:ph element of a placeholder (undefined: not one) */
export function phXml(ph: ShapeInfo['ph']): string | undefined {
  const m = ph && PH[ph.type]
  if (!m) return undefined
  const idx = m[1] === 'pos' ? Math.max(1, ph!.pos) : m[1]
  const vert = ph!.type === 17 || ph!.type === 18 || ph!.type === 25 ? ' orient="vert"' : ''
  return `<p:ph${m[0] ? ` type="${m[0]}"` : ''}${vert}${idx !== undefined ? ` idx="${idx}"` : ''}/>`
}


export interface DrawCtx {
  doc: PptDocument
  blips: BlipStore
  /** media file name of a picture (undefined: none a viewer can hold) */
  media: (pib: number) => Promise<string | undefined>
  /** media file name of a pattern bitmap in two colors */
  pattern: (pib: number, fore: string, back: string) => Promise<string | undefined>
  part: Part
  env: TextEnv
  /** the slide's text list (OutlineTextRefAtom indexes into it) */
  slide?: SlideRef
  masters: Map<number, Props>
  /** cNvPr ids */
  ids: { n: number }
  /** shapes left out (placeholders of a master shown elsewhere…) */
  skip?: (s: ShapeInfo) => boolean
  /** a replacement text for a shape (footer values) */
  textFor?: (s: ShapeInfo, block: TextBlock | undefined) => TextBlock | undefined
}

interface Box {
  x: number
  y: number
  w: number
  h: number
  rot: number
  flipH: boolean
  flipV: boolean
}

/** the shape's frame (rotated by 45-135 or 225-315 degrees the anchor holds the turned box: width and height swap) */
function frameOf(s: ShapeInfo): Box | undefined {
  if (!s.anchor) return undefined
  const [l, t, r, b] = s.anchor
  let w = Math.max(0, r - l)
  let h = Math.max(0, b - t)
  let x = l
  let y = t
  const rot = rotationOf(s.props)
  if (turned(rot)) {
    const cx = x + w / 2
    const cy = y + h / 2
    ;[w, h] = [h, w]
    x = cx - w / 2
    y = cy - h / 2
  }
  return { x, y, w, h, rot, flipH: !!(s.flags & 0x40), flipV: !!(s.flags & 0x80) }
}

const C = 27273042316900
const coord = (v: number) => Math.max(-C, Math.min(C, emu(v)))
const ext = (v: number) => Math.max(0, Math.min(C, emu(v)))

/** the a:xfrm of a frame in master units (of a group: with the space of its children) */
function frameXml(b: Box, child?: [number, number, number, number]): string {
  const ch = child ? { x: coord(child[0]), y: coord(child[1]), cx: ext(child[2]), cy: ext(child[3]) } : undefined
  return xfrmXml({ x: coord(b.x), y: coord(b.y), cx: ext(b.w), cy: ext(b.h), rot: b.rot, flipH: b.flipH, flipV: b.flipV }, ch)
}

/** Writes the shapes of drawings into one part (a slide, layout, master or notes page). */
export class DrawingWriter {
  constructor(private c: DrawCtx) {}

  /** the color context of a shape (its own fill and line colors for colors defined relative to them) */
  private colors(p: Props) {
    return shapeColors(p, this.c.env.scheme)
  }

  /** DrawingML fill of a shape (undefined: not filled) */
  async fill(p: Props, picture = true): Promise<string | undefined> {
    const ctx = this.colors(p)
    const type = p.num(P.fillType, 0)
    let name: string | undefined
    // a pattern's bitmap is recolored with the fill's colors and tiled; a picture fill takes the picture
    if (picture && p.flag(P.fillBooleans, 4, true)) {
      if (type === 1) name = await this.c.pattern(p.num(P.fillBlip, 0), ctx.fill ?? 'FFFFFF', ctx.fillBack ?? 'FFFFFF')
      else if (type === 2 || type === 3) name = await this.c.media(p.num(P.fillBlip, 0))
    }
    return fillXml(p, ctx, name ? () => this.c.part.rel('image', `../media/${name}`) : undefined)
  }

  /** DrawingML line (undefined: no line); `explicitOnly`: only a line turned on explicitly (pictures) */
  line(p: Props, explicitOnly = false): string | undefined {
    const on = explicitOnly ? lineExplicit(p) : p.flag(P.lineBooleans, 3, true)
    return on ? lineXml(p, this.colors(p)) : undefined
  }

  /** an outer shadow (effectLst) when the shape has one */
  private shadow(p: Props): string {
    if (!p.flag(0x023f, 1, false)) return ''
    const dx = p.int(0x0205, 25400)
    const dy = p.int(0x0206, 25400)
    const dist = Math.round(Math.min(2147483647, Math.hypot(dx, dy)))
    const dir = Math.round(((((Math.atan2(dy, dx) * 180) / Math.PI) % 360) + 360) % 360) * 60000
    return `<a:effectLst><a:outerShdw dist="${dist}" dir="${dir % 21600000}" algn="ctr" rotWithShape="0">${srgb(this.colors(p).shadow, p.fixed(0x0204, 1))}</a:outerShdw></a:effectLst>`
  }

  /** the shapes of a drawing (its group tree) */
  async drawing(dg: Rec | undefined): Promise<string> {
    const top = dg?.kid(RT.SpgrContainer)
    return top ? this.children(top, false, 0) : ''
  }

  /** the background shape's fill of a drawing */
  async background(dg: Rec | undefined): Promise<string | undefined> {
    const bg = dg?.kids().find((k) => k.type === RT.SpContainer)
    if (!bg) return undefined
    const s = shapeInfo(bg, this.c.masters)
    return this.fill(s.props)
  }

  private async children(grp: Rec, inGroup: boolean, depth: number): Promise<string> {
    if (depth > MAX_DEPTH) return ''
    let out = ''
    const kids = grp.kids()
    for (let i = 0; i < kids.length; i++) {
      const k = kids[i]
      // the first shape of a group container describes the group itself
      if (i === 0 && k.type === RT.SpContainer) continue
      try {
        if (k.type === RT.SpgrContainer) out += await this.group(k, inGroup, depth + 1)
        else if (k.type === RT.SpContainer) out += await this.shape(shapeInfo(k, this.c.masters, inGroup))
      } catch {
        // a malformed shape must not break the slide
      }
    }
    return out
  }

  private nv(tag: string, s: ShapeInfo | undefined, name: string, extra: string, nvPr = '<p:nvPr/>'): string {
    const id = ++this.c.ids.n
    const own = s?.props.str(P.shapeName)
    const descr = s?.props.str(P.description)
    const click = s ? this.click(s) : ''
    const nm = escAttr(own || `${name} ${id}`)
    const cNvPr = `<p:cNvPr id="${id}" name="${nm}"${descr ? ` descr="${escAttr(descr)}"` : ''}${click ? `>${click}</p:cNvPr>` : '/>'}`
    return `<p:nv${tag}Pr>${cNvPr}${extra}${nvPr}</p:nv${tag}Pr>`
  }

  /** a shape's click action (hlinkClick) */
  private click(s: ShapeInfo): string {
    const info = s.clientData?.kid(RT.InteractiveInfo, 0)
    return info ? this.c.env.link(info) : ''
  }

  private async group(grp: Rec, inGroup: boolean, depth: number): Promise<string> {
    const first = grp.kids()[0]
    if (!first || first.type !== RT.SpContainer) return this.children(grp, inGroup, depth)
    const s = shapeInfo(first, this.c.masters, inGroup)
    if (this.hidden(s) || (this.c.skip && this.c.skip(s))) return ''
    const f = frameOf(s)
    const kids = await this.children(grp, true, depth)
    if (!kids) return ''
    const spgr = first.kid(RT.FSPGR)
    if (!f) return kids
    let child: [number, number, number, number] = [f.x, f.y, f.w, f.h]
    if (spgr) {
      const [l, t, r, b] = [spgr.i32(0), spgr.i32(4), spgr.i32(8), spgr.i32(12)]
      if (r > l && b > t) child = [l, t, r - l, b - t]
    }
    return `<p:grpSp>${this.nv('GrpSp', s, 'Group', '<p:cNvGrpSpPr/>')}<p:grpSpPr>${frameXml(f, child)}</p:grpSpPr>${kids}</p:grpSp>`
  }

  private hidden(s: ShapeInfo): boolean {
    return !!(s.flags & 0x8) || s.props.flag(P.groupBooleans, 1, false)
  }

  /** the text of a shape: its own text records, or its slide's placeholder text */
  textOf(s: ShapeInfo): TextBlock | undefined {
    const tb = s.textbox
    let block: TextBlock | undefined
    if (tb) {
      const ref = tb.kid(RT.OutlineTextRefAtom)
      const group = ref ? this.c.slide?.texts[ref.u32(0)] : undefined
      block = readText(group ?? [], tb.kids())
      if (block) {
        const own = ppt9(s.clientData).find((r) => r.type === 0x0fac)
        const outline = ref && !own ? this.c.doc.outline9.get(this.c.slide?.slideId ?? -1)?.find((o) => o.type === block!.type)?.style : undefined
        const style = own ?? outline
        if (style) block.pf9 = readStyle9(style)
      }
    }
    return this.c.textFor ? this.c.textFor(s, block) : block
  }

  async shape(s: ShapeInfo): Promise<string> {
    if (this.hidden(s) || (this.c.skip && this.c.skip(s))) return ''
    const f = frameOf(s)
    if (!f) return ''
    const p = s.props
    const ph = phXml(s.ph)
    const pib = p.get(P.pib)
    if (pib) {
      const pic = await this.picture(s, f, pib)
      if (pic) return pic
    }
    // a picture frame or object whose picture is missing (or one no viewer shows) is left out
    if ((s.spt === 75 || s.flags & 0x10) && !s.textbox) return ''
    const block = this.textOf(s)
    const wordArt = wordArtText(s)
    const body = block && block.text.length ? paragraphsXml(block, this.c.env) : wordArt ? this.wordArt(s, wordArt, f) : ''
    const hasText = /<a:(r|fld)[ >]/.test(body)

    const fill = s.spt >= 136 && s.spt <= 175 && wordArt && !(block && block.text.length) ? undefined : await this.fill(p)
    const geom = geomXml(s.spt, p, f.w, f.h, !!fill)
    // WordArt: the fill and line color the letters, not the frame
    const glyphs = !!wordArt && !(block && block.text.length)
    const ln = glyphs ? undefined : this.line(p)
    const line = isLineType(s.spt) && !hasText
    if (line) {
      if (!ln) return ''
      return `<p:cxnSp>${this.nv('CxnSp', s, 'Connector', '<p:cNvCxnSpPr/>')}<p:spPr>${frameXml(f)}${geom}${ln}${this.shadow(p)}</p:spPr></p:cxnSp>`
    }
    if (!ph && !hasText && !fill && !ln) return ''
    const txBody = hasText || ph ? `<p:txBody>${this.bodyPr(p, block === undefined && !!wordArt)}<a:lstStyle/>${body || '<a:p><a:endParaRPr lang="en-US" dirty="0"/></a:p>'}</p:txBody>` : ''
    const nvPr = ph ? `<p:nvPr>${ph}</p:nvPr>` : '<p:nvPr/>'
    const locks = ph ? '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>' : `<p:cNvSpPr${hasText && !fill && !ln ? ' txBox="1"' : ''}/>`
    const kind = ph ? 'Placeholder' : hasText ? 'TextBox' : 'Shape'
    return (
      `<p:sp>${this.nv('Sp', s, kind, locks, nvPr)}<p:spPr>${frameXml(f)}${geom}${fill ?? '<a:noFill/>'}${ln ?? '<a:ln><a:noFill/></a:ln>'}${this.shadow(p)}</p:spPr>` +
      `${txBody}</p:sp>`
    )
  }

  /** a text body's bodyPr from the shape's text properties */
  private bodyPr(p: Props, wordArt = false): string {
    const fit = p.flag(P.textBooleans, 1, false)
    return `<a:bodyPr${anchorAttrs(p, wordArt)} rtlCol="0">${fit ? '<a:spAutoFit/>' : '<a:noAutofit/>'}</a:bodyPr>`
  }

  /** WordArt: its text in its font, colored like the shape's fill, sized to the frame */
  private wordArt(s: ShapeInfo, text: string, f: Box): string {
    const p = s.props
    const font = p.str(P.gtextFont)
    const color = this.colors(p).fill ?? '000000'
    const lines = text.replace(/[\r\n]+$/, '').split(/\r\n|\r|\n|\u000b/)
    const size = Math.max(1, Math.min(4000, Math.round((f.h / 8 / Math.max(1, lines.length)) * 0.8)))
    const latin = font ? `<a:latin typeface="${escAttr(font)}"/>` : ''
    const bold = p.flag(0x00ff, 5, false) ? ' b="1"' : ''
    const italic = p.flag(0x00ff, 4, false) ? ' i="1"' : ''
    return lines
      .map((l) => `<a:p><a:pPr algn="ctr"><a:buNone/></a:pPr>${l ? `<a:r><a:rPr lang="en-US" sz="${size * 100}"${bold}${italic} dirty="0">${solid(color)}${latin}</a:rPr><a:t>${escText(l)}</a:t></a:r>` : ''}<a:endParaRPr lang="en-US" sz="${size * 100}" dirty="0"/></a:p>`)
      .join('')
  }

  /** a picture (also an OLE object's preview); undefined when its image is missing or not one Office or a browser shows */
  private async picture(s: ShapeInfo, f: Box, pib: number): Promise<string | undefined> {
    const name = await this.c.media(pib)
    if (!name) return undefined
    const p = s.props
    const rid = this.c.part.rel('image', `../media/${name}`)
    const src = srcRectXml(p)
    const ln = this.line(p, true)
    const ph = phXml(s.ph)
    return (
      `<p:pic>${this.nv('Pic', s, s.flags & 0x10 ? 'Object' : 'Picture', '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>', ph ? `<p:nvPr>${ph}</p:nvPr>` : '<p:nvPr/>')}` +
      `<p:blipFill>${blipXml(p, rid)}${src}<a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
      `<p:spPr>${frameXml(f)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${ln ?? '<a:ln><a:noFill/></a:ln>'}${this.shadow(p)}</p:spPr></p:pic>`
    )
  }
}

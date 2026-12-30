/** Where a sheet's charts are (their MSODRAWING records, [MS-ODRAW]) → the XLSX drawing part that places them. */
import type { SheetModel } from './sheet'

/** a cell corner: 0-based column and row, the offset into them in 1/1024 of the column's width and 1/256 of the row's height */
interface Corner {
  c: number
  dx: number
  r: number
  dy: number
}

export interface Anchor {
  from: Corner
  to: Corner
  /** 0 moves and sizes with the cells, 2 moves only, 3 neither */
  flags: number
  /** of a shape in a group: the part of the group's place (above) that is its own, left, top, right, bottom in 0…1 */
  part?: Part
}

type Part = [number, number, number, number]

export interface SheetChart {
  anchor: Anchor
  /** where the chart's substream starts (its BOF) */
  pos: number
}

const CLIENT_ANCHOR = 0xf010
const CHILD_ANCHOR = 0xf00f
const GROUP_COORDS = 0xf009
const GROUP = 0xf003
const SHAPE = 0xf004
/** as deep as groups are followed */
const MAX_DEPTH = 32
const EMU_PER_PX = 9525
const EMU_PER_PT = 12700
/** the most columns or rows a group's place is walked over, to find where its shapes are */
const MAX_SPAN = 4096

/** a group being read: where it ends in the drawing's bytes, its coordinates and where it is placed */
interface Group {
  end: number
  coords?: Part
  place?: Anchor
}

/**
 * Where the shapes of a sheet's drawing are. Its records ([MS-ODRAW]) come in pieces, one MSODRAWING record for each
 * shape with the OBJ record after it, and a group's container runs over the pieces of all its shapes: so the pieces are
 * read as one stream, and the groups open in it are kept.
 */
export class Shapes {
  private at = 0
  private open: Group[] = []

  /** reads the next piece; the place of the last shape in it */
  read(b: Uint8Array): Anchor | undefined {
    const dv = new DataView(b.buffer, b.byteOffset, b.byteLength)
    const rect = (p: number): Part => [dv.getInt32(p, true), dv.getInt32(p + 4, true), dv.getInt32(p + 8, true), dv.getInt32(p + 12, true)]
    let anchor: Anchor | undefined
    /** the shape being read: its group coordinates make it the head of the innermost group */
    let coords: Part | undefined
    for (let p = 0; p + 8 <= b.length; ) {
      const type = dv.getUint16(p + 2, true)
      const len = dv.getUint32(p + 4, true)
      const container = (b[p] & 0xf) === 0xf
      while (this.open.length && this.at + p >= this.open[this.open.length - 1].end) this.open.pop()
      p += 8
      if (type === GROUP && this.open.length < MAX_DEPTH) this.open.push({ end: this.at + p + len })
      else if (type === SHAPE) coords = undefined
      else if (type === GROUP_COORDS && len >= 16 && p + 16 <= b.length) coords = rect(p)
      else if (type === CLIENT_ANCHOR && len >= 18 && p + 18 <= b.length) {
        const [flags, c1, dx1, r1, dy1, c2, dx2, r2, dy2] = Array.from({ length: 9 }, (_, i) => dv.getUint16(p + i * 2, true))
        anchor = { flags: flags & 3, from: { c: c1, dx: dx1, r: r1, dy: dy1 }, to: { c: c2, dx: dx2, r: r2, dy: dy2 } }
        this.head(coords, anchor)
      } else if (type === CHILD_ANCHOR && len >= 16 && p + 16 <= b.length) {
        // in the coordinates of the group it is in: the innermost one, or the one around that for a group's own head
        const own = this.open.length - (coords ? 2 : 1)
        const group = this.open[own]
        anchor = group?.place && group.coords ? within(group.place, group.coords, rect(p)) : undefined
        if (anchor) this.head(coords, anchor)
      }
      // a container's records follow its header
      if (!container) p += len
    }
    this.at += b.length
    return anchor
  }

  private head(coords: Part | undefined, place: Anchor) {
    const group = this.open[this.open.length - 1]
    if (coords && group && !group.place) Object.assign(group, { coords, place })
  }
}

/** the place of a shape at `child` in the coordinates `of` a group placed at `place` */
function within(place: Anchor, of: Part, child: Part): Anchor {
  const [l, t, r, b] = place.part ?? [0, 0, 1, 1]
  const at = (v: number, from: number, to: number, a: number, z: number) => a + (z - a) * Math.max(0, Math.min(1, (v - from) / (to - from || 1)))
  return { ...place, part: [at(child[0], of[0], of[2], l, r), at(child[1], of[1], of[3], t, b), at(child[2], of[0], of[2], l, r), at(child[3], of[1], of[3], t, b)] }
}

const graphicFrame = (k: number) =>
  `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${k + 2}" name="Chart ${k + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
  '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
  `<c:chart r:id="rId${k + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/>`

const wsDr = (body: string) =>
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
  `${body}</xdr:wsDr>`

/** the drawing part of a chart sheet: its chart from the top left, `w` × `h` px */
export const chartSheetDrawingXml = ({ w, h }: { w: number; h: number }) =>
  wsDr(`<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="${w * EMU_PER_PX}" cy="${h * EMU_PER_PX}"/>${graphicFrame(0)}</xdr:absoluteAnchor>`)

/** the drawing part placing charts; chart k is relationship rId(k + 1) */
export function drawingXml(m: SheetModel, anchors: Anchor[]): string {
  // by column once: a file can hold very many COLINFO records (a sheet has 256 columns)
  const byCol: (SheetModel['cols'][number] | undefined)[] = []
  for (const x of m.cols) for (let c = x.first; c <= Math.min(x.last, 255); c++) byCol[c] ??= x
  /** a column's width as the XLSX reader takes it, px */
  const colPx = (c: number) => {
    const info = byCol[c]
    if (info) return info.hidden ? 0 : Math.round(info.width * 7)
    return m.stdWidth ? Math.round(m.stdWidth * 7) : (m.defColWidth ?? 8) * 7 + 8
  }
  const rowPt = (r: number) => {
    const info = m.rows.get(r)
    return info?.hidden ? 0 : (info?.ht ?? m.defRowHeight ?? 12.75)
  }
  /** a shape's corners: its own, or its part of the group's */
  const corners = (a: Anchor): [Corner, Corner] => {
    if (!a.part) return [a.from, a.to]
    // along one direction: the sizes from the group's first column (or row) on, and the px of each end of it
    const span = (i0: number, o0: number, i1: number, o1: number, size: (i: number) => number, unit: number, f0: number, f1: number): [number, number][] => {
      const start = (Math.min(o0, unit) / unit) * size(i0)
      let end = (Math.min(o1, unit) / unit) * size(i1) - start
      for (let i = i0; i < Math.min(i1, i0 + MAX_SPAN); i++) end += size(i)
      return [f0, f1].map((f) => {
        let at = start + f * end
        let i = i0
        while (at >= size(i) && i < Math.min(i1, i0 + MAX_SPAN)) at -= size(i++)
        return [i, size(i) ? Math.round((at / size(i)) * unit) : 0] as [number, number]
      })
    }
    const [l, t, r, b] = a.part
    const x = span(a.from.c, a.from.dx, a.to.c, a.to.dx, colPx, 1024, l, r)
    const y = span(a.from.r, a.from.dy, a.to.r, a.to.dy, rowPt, 256, t, b)
    return [
      { c: x[0][0], dx: x[0][1], r: y[0][0], dy: y[0][1] },
      { c: x[1][0], dx: x[1][1], r: y[1][0], dy: y[1][1] },
    ]
  }
  const corner = (tag: string, p: Corner) =>
    `<xdr:${tag}><xdr:col>${p.c}</xdr:col><xdr:colOff>${Math.round((Math.min(p.dx, 1024) / 1024) * colPx(p.c) * EMU_PER_PX)}</xdr:colOff>` +
    `<xdr:row>${p.r}</xdr:row><xdr:rowOff>${Math.round((Math.min(p.dy, 256) / 256) * rowPt(p.r) * EMU_PER_PT)}</xdr:rowOff></xdr:${tag}>`
  const frames = anchors.map((a, k) => {
    const [from, to] = corners(a)
    return `<xdr:twoCellAnchor editAs="${a.flags === 3 ? 'absolute' : a.flags === 2 ? 'oneCell' : 'twoCell'}">${corner('from', from)}${corner('to', to)}${graphicFrame(k)}</xdr:twoCellAnchor>`
  })
  return wsDr(frames.join(''))
}

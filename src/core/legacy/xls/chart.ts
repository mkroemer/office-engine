/**
 * A chart ([MS-XLS] 2.1.7.20.1: a chart sheet's substream, or one inside a worksheet's) → a DrawingML chart part: every
 * kind of chart group but surfaces, in 2D and 3D, combined as the file has them, with their series, categories, title,
 * legend, axes and data labels. A chart that cannot be written so (a surface, one without a series) is written without
 * series, which the views show as a box that says it is a chart.
 */
import { escAttr, escText } from '../../raw'
import { R, str8At } from './biff'
import { formulaText, type FormulaEnv } from './formula'
import type { Font, Palette } from './styles'

/** chart record ids */
const C = {
  Chart: 0x1002,
  Series: 0x1003,
  DataFormat: 0x1006,
  LineFormat: 0x1007,
  MarkerFormat: 0x1009,
  AreaFormat: 0x100a,
  PieFormat: 0x100b,
  AttachedLabel: 0x100c,
  SeriesText: 0x100d,
  ChartFormat: 0x1014,
  Legend: 0x1015,
  Bar: 0x1017,
  Line: 0x1018,
  Pie: 0x1019,
  Area: 0x101a,
  Scatter: 0x101b,
  CrtLine: 0x101c,
  Axis: 0x101d,
  Tick: 0x101e,
  ValueRange: 0x101f,
  CatSerRange: 0x1020,
  AxisLine: 0x1021,
  Text: 0x1025,
  FontX: 0x1026,
  ObjectLink: 0x1027,
  Frame: 0x1032,
  Begin: 0x1033,
  End: 0x1034,
  PlotArea: 0x1035,
  Chart3d: 0x103a,
  AxisParent: 0x1041,
  ShtProps: 0x1044,
  DropBar: 0x103d,
  Radar: 0x103e,
  Surf: 0x103f,
  RadarArea: 0x1040,
  SerToCrt: 0x1045,
  SerParent: 0x104a,
  IFmt: 0x104e,
  BRAI: 0x1051,
  SerFmt: 0x105d,
  Bar3DShape: 0x105f,
  BopPop: 0x1061,
  AxcExt: 0x1062,
  SIIndex: 0x1065,
  GelFrame: 0x1066,
  BopPopCustom: 0x1067,
} as const

/** the records that say what a chart group draws */
const KINDS: number[] = [C.Bar, C.Line, C.Pie, C.Area, C.Scatter, C.Surf, C.Radar, C.RadarArea, C.BopPop]

/** as many chart groups and series as a chart of Excel's has */
const MAX_GROUPS = 10
const MAX_SERIES = 255

export interface ChartEnv {
  formulas: FormulaEnv
  palette: Palette
  font(index: number): Font | undefined
  /** a number format's code */
  format(id: number): string | undefined
  /** the workbook counts its dates from 1904 */
  date1904: boolean
}

/**
 * A date of a date axis as the serial `c:min` and the others are. AxcExt counts it in the axis' base unit (0 days, 1 months,
 * 2 years) from January 1900, or 1904 (LibreOffice's `lclGetSerialDay`). Excel 2007 is said to write days whatever the
 * unit (a comment there): a count no date reaches, past the year 2500, is taken as days.
 */
function axisSerial(n: number, unit: number, date1904: boolean): number {
  if ((unit !== 1 || n > 7200) && (unit !== 2 || n > 600)) return n
  const base = date1904 ? 1904 : 1900
  const day = unit === 1 ? Date.UTC(base + Math.floor(n / 12), n % 12, 1) : Date.UTC(base + n, 0, 1)
  if (date1904) return (day - Date.UTC(1904, 0, 1)) / 864e5
  // (Excel has a 29 February 1900: serials before it are one less)
  return (day - Date.UTC(1899, 11, 30)) / 864e5 - (day < Date.UTC(1900, 2, 1) ? 1 : 0)
}

/** a record and the records between the Begin and End after it */
interface Node {
  type: number
  b: Uint8Array
  kids: Node[]
}

const u16 = (b: Uint8Array, o: number) => (o + 1 < b.length ? b[o] | (b[o + 1] << 8) : 0)
const i16 = (b: Uint8Array, o: number) => (u16(b, o) << 16) >> 16
const u32 = (b: Uint8Array, o: number) => (u16(b, o) + u16(b, o + 2) * 0x10000) >>> 0
const f64 = (b: Uint8Array, o: number) => (o + 8 <= b.length ? new DataView(b.buffer, b.byteOffset + o, 8).getFloat64(0, true) : 0)
const kid = (n: Node | undefined, type: number) => n?.kids.find((k) => k.type === type)
const kids = (n: Node | undefined, type: number) => n?.kids.filter((k) => k.type === type) ?? []

/** the chart's records as a tree, from its BOF at `pos` to its EOF */
function readTree(data: Uint8Array, pos: number): Node {
  const root: Node = { type: R.BOF, b: data.subarray(pos + 4, pos + 4), kids: [] }
  const open = [root]
  // substreams inside the chart's (a chart sheet's embedded objects): skipped to their own EOF
  let nested = 0
  pos += 4 + u16(data, pos + 2)
  while (pos + 4 <= data.length) {
    const type = u16(data, pos)
    const end = pos + 4 + u16(data, pos + 2)
    const top = open[open.length - 1]
    if (type === R.BOF) nested++
    else if (nested) {
      if (type === R.EOF) nested--
    } else if (type === R.EOF) break
    else if (type === C.Begin) open.push(top.kids[top.kids.length - 1] ?? top)
    else if (type === C.End) {
      if (open.length > 1) open.pop()
    } else top.kids.push({ type, b: data.subarray(pos + 4, end), kids: [] })
    pos = end
  }
  return root
}

/** the values saved with the chart: by kind (1 values, 2 categories) and series, [point, value] */
function readCache(root: Node): Map<string, [number, string | number][]> {
  const out = new Map<string, [number, string | number][]>()
  let kind = 0
  for (const { type, b } of root.kids) {
    if (type === C.SIIndex) kind = u16(b, 0)
    if (!kind || (type !== R.NUMBER && type !== R.LABEL)) continue
    const key = `${kind}|${u16(b, 2)}`
    const list = out.get(key) ?? []
    list.push([u16(b, 0), type === R.NUMBER ? f64(b, 6) : str8At(b, 8, u16(b, 6)).text])
    out.set(key, list)
  }
  return out
}

const val = (tag: string, v: string | number) => `<c:${tag} val="${v}"/>`
const flag = (tag: string, on: boolean) => val(tag, on ? 1 : 0)
/** text without the control characters XML cannot hold */
const plain = (s: string) => escText(s.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, ''))
const solid = (rgb: string) => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`
const rgbAt = (b: Uint8Array, o: number) => [b[o], b[o + 1], b[o + 2]].map((x) => (x ?? 0).toString(16).padStart(2, '0')).join('').toUpperCase()

/** a GelFrame's solid fill color: the full color Excel 2007+ writes next to the palette's nearest one */
function gelColor(b: Uint8Array | undefined): string | undefined {
  if (!b) return undefined
  let color: string | undefined
  for (let i = 0, n = u16(b, 0) >> 4; i < n && 8 + i * 6 + 6 <= b.length; i++) {
    const at = 8 + i * 6
    const id = u16(b, at) & 0x3fff
    if (id === 0x0180 && u32(b, at + 2)) return undefined
    // (a scheme or system color has other flags)
    if (id === 0x0181 && !(b[at + 5] & ~2)) color = rgbAt(b, at + 2)
  }
  return color
}

const DASH = ['', 'dash', 'dot', 'dashDot', 'lgDashDotDot']

function lineXml(line: Node | undefined, auto: string): string {
  if (!line || u16(line.b, 8) & 1) return auto
  const style = u16(line.b, 4)
  if (style === 5) return '<a:ln><a:noFill/></a:ln>'
  // widths: -1 a hairline, 0 thin, 1 medium, 2 thick
  const w = [3175, 9525, 19050, 28575][i16(line.b, 6) + 1] ?? 9525
  return `<a:ln w="${w}">${solid(rgbAt(line.b, 0))}${DASH[style] ? `<a:prstDash val="${DASH[style]}"/>` : ''}</a:ln>`
}

/** c:spPr from the fill and line under a node; `fill`, `line`: what "automatic" stands for */
function shapeXml(n: Node | undefined, fill = '', line = ''): string {
  const area = kid(n, C.AreaFormat)
  if (area && !(u16(area.b, 10) & 1)) {
    const pattern = u16(area.b, 8)
    fill = pattern ? solid((pattern === 1 && gelColor(kid(n, C.GelFrame)?.b)) || rgbAt(area.b, 0)) : '<a:noFill/>'
  }
  const x = fill + lineXml(kid(n, C.LineFormat), line)
  return x ? `<c:spPr>${x}</c:spPr>` : ''
}

type Kind = 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'ofPie' | 'scatter' | 'bubble' | 'radar'

/** the kind of a chart group by its record; undefined for one not converted (a surface) */
function kindOf(rec: Node): Kind | undefined {
  if (rec.type === C.Pie) return u16(rec.b, 2) ? 'doughnut' : 'pie'
  if (rec.type === C.Scatter) return u16(rec.b, 4) & 1 ? 'bubble' : 'scatter'
  const kinds: Record<number, Kind> = { [C.Bar]: 'bar', [C.Line]: 'line', [C.Area]: 'area', [C.BopPop]: 'ofPie', [C.Radar]: 'radar', [C.RadarArea]: 'radar' }
  return kinds[rec.type]
}

const NS_CHART = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const chartSpace = (chart: string, look = '') => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace ${NS_CHART}>${val('roundedCorners', 0)}<c:chart>${chart}</c:chart>${look}</c:chartSpace>`

/** a chart without series, for one that cannot be written: the views show it as a box, and it keeps its place */
export function emptyChartXml(title = ''): string {
  const axis = (tag: string, id: number, cross: number, pos: string) =>
    `<c:${tag}>${val('axId', id)}<c:scaling>${val('orientation', 'minMax')}</c:scaling>${val('delete', 0)}${val('axPos', pos)}${val('crossAx', cross)}</c:${tag}>`
  return chartSpace(
    `${title}${flag('autoTitleDeleted', !title)}<c:plotArea><c:layout/><c:barChart>${val('barDir', 'col')}${val('axId', 1)}${val('axId', 2)}</c:barChart>${axis('catAx', 1, 2, 'b')}${axis('valAx', 2, 1, 'l')}</c:plotArea>`,
  )
}

/** the size of a chart sheet's chart, px: its Chart record's, in points as 16.16 fixed */
export function chartSheetSize(data: Uint8Array, pos: number): { w: number; h: number } {
  const b = kid(readTree(data, pos), C.Chart)?.b
  const px = (at: number, or: number) => {
    const v = b && b.length >= 16 ? (u32(b, at) / 65536) * (96 / 72) : 0
    return Math.round(v >= 50 && v <= 4000 ? v : or)
  }
  return { w: px(8, 960), h: px(12, 620) }
}

/** Writes the chart part of the chart at `pos` on sheet `sheet`. */
export function chartXml(env: ChartEnv, data: Uint8Array, pos: number, sheet: number): string {
  const root = readTree(data, pos)
  const chart = kid(root, C.Chart)
  const cache = readCache(root)
  // the axis groups (primary, secondary) and their chart groups, which series name by their place in the file
  const parents = kids(chart, C.AxisParent)
  const groups = parents.flatMap((p, set) =>
    kids(p, C.ChartFormat).map((g) => {
      const rec = g.kids.find((k) => KINDS.includes(k.type))
      return { g, set, rec, kind: rec && kindOf(rec), three: kid(g, C.Chart3d) }
    }),
  )
  if (groups.length > MAX_GROUPS) return emptyChartXml()

  /** the record with a text's own color and rotation: a Text itself, or an axis' Tick */
  const ownOf = (n: Node | undefined) => (n?.type === C.Text ? n.b : kid(n, C.Tick)?.b)
  /** the color where it is not automatic (the font's counts then) */
  const ownColor = (n: Node | undefined) => {
    const b = ownOf(n)
    return b && b.length > 25 && !(u16(b, 24) & 1) ? rgbAt(b, 4) : undefined
  }
  /** <a:bodyPr> with the text's rotation: 1 to 90 degrees turn left, 91 to 180 turn right, 255 stacks the letters */
  const bodyPr = (n: Node | undefined) => {
    const b = ownOf(n)
    const at = n?.type === C.Text ? 30 : 28
    if (!b || b.length < at + 2) return '<a:bodyPr/>'
    // (Excel goes by the angle whether or not fAutoRotate is set; 0 is written so that it does not turn the text itself)
    const turn = u16(b, at)
    if (turn === 255) return '<a:bodyPr vert="wordArtVert"/>'
    return turn <= 180 ? `<a:bodyPr rot="${(turn > 90 ? turn - 90 : -turn) * 60000 || 0}" vert="horz"/>` : '<a:bodyPr/>'
  }
  /** the attributes and color of a font, as run properties `tag` */
  const runXml = (tag: string, n: Node | undefined) => {
    const f = kid(n, C.FontX) ? env.font(u16(kid(n, C.FontX)!.b, 0)) : undefined
    const rgb = ownColor(n) ?? (f && env.palette.rgb(f.color))
    const attrs = f ? ` sz="${Math.min(400000, Math.max(100, f.height * 5))}" b="${f.weight >= 600 ? 1 : 0}" i="${f.italic ? 1 : 0}"` : ''
    return `<a:${tag}${attrs}>${rgb ? solid(rgb) : ''}</a:${tag}>`
  }
  const textLook = (n: Node | undefined) =>
    kid(n, C.FontX) || ownColor(n) || bodyPr(n) !== '<a:bodyPr/>' ? `<c:txPr>${bodyPr(n)}<a:lstStyle/><a:p><a:pPr>${runXml('defRPr', n)}</a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>` : ''

  const textOf = (n: Node | undefined) => {
    const b = kid(n, C.SeriesText)?.b
    return b && b.length > 3 ? str8At(b, 3, b[2]).text : ''
  }
  /** the title linked to `target`: 1 the chart, 2 the value axis, 3 the category axis */
  const titleXml = (at: Node | undefined, target: number) => {
    const n = kids(at, C.Text).find((t) => u16(kid(t, C.ObjectLink)?.b ?? new Uint8Array(0), 0) === target)
    // fDeleted: the user took the title away, its text may still be there
    if (!n || u16(n.b, 24) & 0x40) return ''
    const text = textOf(n)
    // a chart title without text is the one Excel makes itself (the only series' name): the XLSX side does the same
    if (!text) return target === 1 ? `<c:title><c:overlay val="0"/>${textLook(n)}</c:title>` : ''
    const paras = text.split(/\r\n|\r|\n/).map((line) => `<a:p><a:r>${runXml('rPr', n)}<a:t>${plain(line)}</a:t></a:r></a:p>`)
    return `<c:title><c:tx><c:rich>${bodyPr(n)}<a:lstStyle/>${paras.join('')}</c:rich></c:tx><c:overlay val="0"/></c:title>`
  }

  /** the cells a series part comes from: 0 its name, 1 values, 2 categories */
  const refOf = (ser: Node, part: number): string | undefined => {
    const b = kids(ser, C.BRAI).find((n) => n.b[0] === part)?.b
    if (!b || b[1] !== 2 || !u16(b, 6)) return undefined
    try {
      const ref = formulaText(env.formulas, b.subarray(8, 8 + u16(b, 6)), undefined, 0, 0, false, sheet)
      if (ref.includes('#REF!')) return undefined
      // Excel drops a reference to a name of the workbook without this prefix
      return ref.includes('!') ? ref : `[0]!${ref}`
    } catch {
      // another workbook's cells: the values saved with the chart
      return undefined
    }
  }
  /** a series' values or categories: the cells, or the values saved with the chart where there are none to name */
  const dataXml = (ser: Node, index: number, part: 1 | 2 | 3, tag = part === 1 ? 'val' : 'cat'): string => {
    const ref = refOf(ser, part)
    const points = cache.get(`${part}|${index}`) ?? []
    const numbers = points.every(([, v]) => typeof v === 'number' && Number.isFinite(v))
    const count = points.reduce((n, [i]) => Math.max(n, i + 1), 0)
    const body = val('ptCount', count) + points.map(([i, v]) => `<c:pt idx="${i}"><c:v>${plain(String(v))}</c:v></c:pt>`).join('')
    const code = '<c:formatCode>General</c:formatCode>'
    if (ref) {
      // the kind of the categories: 1 numbers, 3 text
      const kind = part !== 2 || u16(ser.b, 0) === 1 ? 'num' : 'str'
      // the saved values go with the reference: they are drawn where the cells cannot be read (a defined name)
      const saved = points.length && (kind === 'str' || numbers) ? `<c:${kind}Cache>${kind === 'num' ? code : ''}${body}</c:${kind}Cache>` : ''
      return `<c:${tag}><c:${kind}Ref><c:f>${escText(ref)}</c:f>${saved}</c:${kind}Ref></c:${tag}>`
    }
    if (!points.length || (part !== 2 && !numbers)) return ''
    const lit = numbers ? 'numLit' : 'strLit'
    return `<c:${tag}><c:${lit}>${body}</c:${lit}></c:${tag}>`
  }

  const wholeOf = (ser: Node) => kids(ser, C.DataFormat).find((f) => u16(f.b, 0) === 0xffff)
  // yi is the plot order; iss, which Excel permutes on its own, only picks the automatic format (POI's external_name.xls)
  const orderOf = (ser: Node, index: number) => {
    const whole = wholeOf(ser)
    return whole ? u16(whole.b, 2) : index
  }

  // the data labels of Text records, by series: `ObjectLink` 4 names the series and the point (0xffff: all of them)
  const labelTexts = new Map<number, Map<number, Node>>()
  for (const t of kids(chart, C.Text)) {
    const link = kid(t, C.ObjectLink)?.b
    if (!link || u16(link, 0) !== 4) continue
    const of = labelTexts.get(u16(link, 2)) ?? new Map<number, Node>()
    labelTexts.set(u16(link, 2), of.set(u16(link, 4), t))
  }
  /** what a label of this Text record or `AttachedLabel` flags shows: value, percent, category, series name, size */
  const shownBy = (flags: number) => [flags & 1, flags & 6, flags & 0x14, flags & 0x40, flags & 0x20].map(Boolean)
  const shownByText = (flags: number) => [flags & 4, flags & 0x1800, flags & 0x4800, 0, flags & 0x2000].map(Boolean)
  const SHOW = ['showVal', 'showPercent', 'showCatName', 'showSerName', 'showBubbleSize']
  /** the places a label can have, by kind of chart: another one Excel would not open */
  const labelPos = (n: Node, kind: Kind, stacked: boolean) => {
    const at = n.b.length >= 30 ? u16(n.b, 28) & 15 : 0
    const pos = ['', 'outEnd', 'inEnd', 'ctr', 'inBase', 't', 'b', 'l', 'r', 'bestFit'][at] ?? ''
    const fits =
      kind === 'pie' || kind === 'ofPie' ? ['outEnd', 'inEnd', 'ctr', 'bestFit']
      : kind === 'bar' ? ['inEnd', 'ctr', 'inBase', ...(stacked ? [] : ['outEnd'])]
      : kind === 'line' || kind === 'scatter' || kind === 'bubble' ? ['t', 'b', 'l', 'r', 'ctr']
      : []
    return fits.includes(pos) ? val('dLblPos', pos) : ''
  }
  const flagsXml = (shown: boolean[]) => val('showLegendKey', 0) + [0, 2, 3, 1, 4].map((i) => flag(SHOW[i], shown[i])).join('')
  const labelsXml = (ser: Node, index: number, kind: Kind, stacked: boolean): string => {
    const texts = labelTexts.get(index)
    /** by point: what it shows and where; `undefined` a label taken away */
    const of = new Map<number, { shown: boolean[]; text?: Node } | null>()
    for (const f of kids(ser, C.DataFormat)) {
      const a = kid(f, C.AttachedLabel)
      if (a) of.set(u16(f.b, 0), { shown: shownBy(u16(a.b, 0)) })
    }
    for (const [point, t] of texts ?? []) of.set(point, u16(t.b, 24) & 0x40 ? null : { shown: shownByText(u16(t.b, 24)), text: t })
    const body = (x: { shown: boolean[]; text?: Node }) => (x.text ? textLook(x.text) + labelPos(x.text, kind, stacked) : '') + flagsXml(x.shown)
    const whole = of.get(0xffff)
    const points = [...of]
      .filter(([p]) => p !== 0xffff)
      .sort((a, b) => a[0] - b[0])
      .map(([p, x]) => `<c:dLbl>${val('idx', p)}${x ? body(x) : val('delete', 1)}</c:dLbl>`)
      .join('')
    const all = whole && whole.shown.some(Boolean)
    if (!all && !points) return ''
    return `<c:dLbls>${points}${all ? body(whole) : flagsXml([])}</c:dLbls>`
  }

  // automatic series colors go through the palette: fills from its chart fills (24 to 63, then 8 to 23), lines from its
  // chart lines (32 to 63, then 8 to 31)
  const autoRgb = (at: number, line: boolean) => env.palette.colors[line ? (at < 32 ? 32 + at : at - 24) : at < 40 ? 24 + at : at - 32]
  const MARKERS = ['none', 'square', 'diamond', 'triangle', 'x', 'star', 'dot', 'dash', 'circle', 'plus']
  const markerXml = (f: Node | undefined) => {
    const b = kid(f, C.MarkerFormat)?.b
    // (an automatic marker is the reader's to choose)
    if (!b || b.length < 12 || u16(b, 10) & 1) return ''
    const symbol = MARKERS[u16(b, 8)] ?? 'none'
    if (symbol === 'none') return `<c:marker>${val('symbol', 'none')}</c:marker>`
    const size = b.length >= 20 ? Math.max(2, Math.min(72, Math.round(u32(b, 16) / 20))) : 5
    const fill = u16(b, 10) & 0x10 ? '<a:noFill/>' : solid(rgbAt(b, 4))
    const edge = u16(b, 10) & 0x20 ? '<a:noFill/>' : solid(rgbAt(b, 0))
    return `<c:marker>${val('symbol', symbol)}${val('size', size)}<c:spPr>${fill}<a:ln>${edge}</a:ln></c:spPr></c:marker>`
  }
  const explosionOf = (f: Node | undefined) => {
    const v = u16(kid(f, C.PieFormat)?.b ?? new Uint8Array(0), 0)
    return v ? val('explosion', Math.min(400, v)) : ''
  }
  const SHAPES = [['box', 'pyramid', 'pyramidToMax'], ['cylinder', 'cone', 'coneToMax']]

  const seriesXml = (ser: Node, index: number, g: { kind: Kind; varied: boolean; filled: boolean; stacked: boolean; three: boolean }): string => {
    const { kind, varied } = g
    const formats = kids(ser, C.DataFormat)
    const whole = wholeOf(ser)
    const order = orderOf(ser, index)
    const at = (whole ? u16(whole.b, 4) : index) % 56
    // lines, scatter and an unfilled radar draw lines, which have their colors from the palette's chart lines
    const lined = (kind === 'line' && !g.three) || kind === 'scatter' || (kind === 'radar' && !g.filled)
    // with colors varied by point none is written, or the series would be drawn in one color
    const auto = varied ? '' : solid(autoRgb(at, false))
    const look = (f: Node | undefined) =>
      lined
        ? ((x) => (x ? `<c:spPr>${x}</c:spPr>` : ''))(lineXml(kid(f, C.LineFormat), varied ? '' : `<a:ln w="9525">${solid(autoRgb(at, true))}</a:ln>`))
        : shapeXml(f, auto, `<a:ln w="9525">${solid('000000')}</a:ln>`)
    const name = refOf(ser, 0)
    const text = textOf(ser)
    const saved = text ? `<c:strCache>${val('ptCount', 1)}<c:pt idx="0"><c:v>${plain(text)}</c:v></c:pt></c:strCache>` : ''
    const tx = name ? `<c:strRef><c:f>${escText(name)}</c:f>${saved}</c:strRef>` : text ? `<c:v>${plain(text)}</c:v>` : ''
    const pie = kind === 'pie' || kind === 'doughnut' || kind === 'ofPie'
    const marked = kind === 'line' || kind === 'scatter' || kind === 'radar'
    const points = formats
      .filter((f) => f !== whole && (kid(f, C.AreaFormat) || (lined && kid(f, C.LineFormat)) || (pie && kid(f, C.PieFormat))))
      .sort((a, b) => u16(a.b, 0) - u16(b.b, 0))
      .map((f) => {
        const idx = val('idx', u16(f.b, 0))
        const marker = marked ? markerXml(f) : ''
        const bubble = kind === 'bar' || kind === 'bubble' ? flag('invertIfNegative', false) : ''
        return `<c:dPt>${idx}${bubble}${marker}${pie ? explosionOf(f) : ''}${look(f)}</c:dPt>`
      })
    const inverted = flag('invertIfNegative', !!(u16(kid(whole, C.AreaFormat)?.b ?? new Uint8Array(0), 10) & 2))
    const smooth = kid(whole, C.SerFmt)?.b
    const smoothed = lined && kind !== 'radar' ? flag('smooth', !!(smooth && u16(smooth, 0) & 1)) : ''
    const head = `<c:ser>${val('idx', index)}${val('order', order)}${tx ? `<c:tx>${tx}</c:tx>` : ''}${look(whole)}`
    const extra = (kind === 'bar' || kind === 'bubble' ? inverted : '') + (marked ? markerXml(whole) : '') + (pie ? explosionOf(whole) : '') + points.join('') + labelsXml(ser, index, kind, g.stacked)
    if (kind === 'scatter' || kind === 'bubble') {
      const size = kind === 'bubble' ? dataXml(ser, index, 3, 'bubbleSize') + val('bubble3D', 0) : smoothed
      return `${head}${extra}${dataXml(ser, index, 2, 'xVal')}${dataXml(ser, index, 1, 'yVal')}${size}</c:ser>`
    }
    const shape = kid(whole, C.Bar3DShape)?.b
    const solidShape = kind === 'bar' && g.three && shape && shape.length >= 2 ? val('shape', SHAPES[shape[0] & 1][shape[1]] ?? 'box') : ''
    return `${head}${extra}${dataXml(ser, index, 2)}${dataXml(ser, index, 1)}${solidShape}${smoothed}</c:ser>`
  }
  const series = kids(chart, C.Series)
    .slice(0, MAX_SERIES)
    .map((ser, index) => ({ ser, index, group: u16(kid(ser, C.SerToCrt)?.b ?? new Uint8Array(0), 0) }))
    // trend lines and error bars are series of their own, tied to the one they belong to
    .filter(({ ser }) => !kid(ser, C.SerParent))

  // by group once: a chart can have very many series
  const byGroup = groups.map(() => [] as typeof series)
  for (const x of series) byGroup[x.group]?.push(x)
  const axId = (set: number, value: boolean) => set * 2 + (value ? 2 : 1)
  /** the axis groups with axes: what kind of axes, and whether one needs a depth axis */
  const used = new Map<number, { x: boolean; across: boolean; deep: boolean }>()
  let view: string | undefined
  const lines = (g: Node, id: number) => {
    const at = g.kids.findIndex((n) => n.type === C.CrtLine && u16(n.b, 0) === id)
    if (at < 0) return undefined
    const next = g.kids[at + 1]
    return lineXml(next?.type === C.LineFormat ? next : undefined, '')
  }
  const lineElement = (tag: string, x: string | undefined) => (x === undefined ? '' : `<c:${tag}>${x ? `<c:spPr>${x}</c:spPr>` : ''}</c:${tag}>`)

  const plots = groups.map(({ g, set, rec, kind, three }, k) => {
    const mine = byGroup[k]
    if (!mine.length || !rec || !kind) return ''
    const varied = !!(u16(g.b, 16) & 1)
    // the XLSX side draws series in the order of the elements
    mine.sort((a, b) => orderOf(a.ser, a.index) - orderOf(b.ser, b.index))
    const round = kind === 'pie' || kind === 'doughnut' || kind === 'ofPie'
    const f = u16(rec.b, kind === 'bar' ? 4 : 0)
    // bars: fStacked 2, f100 4; lines and areas: fStacked 1, f100 2
    const [stacked, percent] = kind === 'bar' ? [f & 2, f & 4] : kind === 'line' || kind === 'area' ? [f & 1, f & 2] : [0, 0]
    const solid3d = !!three && (kind === 'bar' || kind === 'line' || kind === 'area' || kind === 'pie')
    const flags3d = three ? u16(three.b, 12) : 0
    // a 3D chart that is not stacked and not clustered has its series one behind another, on a depth axis
    const deep = solid3d && !round && (kind === 'line' || (!stacked && !percent && (kind !== 'bar' || !(flags3d & 2))))
    // (a 3D line is a ribbon at its own depth, never stacked)
    const grouping = solid3d && kind === 'line' ? 'standard' : percent ? 'percentStacked' : stacked ? 'stacked' : kind === 'bar' && !deep ? 'clustered' : 'standard'
    const filled = rec.type === C.RadarArea
    const sers = mine.map((s) => seriesXml(s.ser, s.index, { kind, varied, filled, stacked: !!(stacked || percent), three: solid3d })).join('')
    const vary = flag('varyColors', varied)
    if (solid3d && view === undefined) {
      const i = (o: number, lo: number, hi: number) => Math.max(lo, Math.min(hi, i16(three!.b, o)))
      // (a pie's rotation is the angle of its first slice, its elevation its tilt)
      view =
        `<c:view3D>${val('rotX', i(2, -90, 90))}${val('rotY', ((i16(three!.b, 0) % 360) + 360) % 360)}` +
        `${flag('rAngAx', !round && !(flags3d & 1))}${val('perspective', i(4, 0, 100) * 2)}</c:view3D>`
    }
    if (!round) {
      const was = used.get(set)
      used.set(set, { x: kind === 'scatter' || kind === 'bubble', across: kind === 'bar' && !!(f & 1), deep: deep || !!was?.deep })
    }
    const ids = round ? '' : val('axId', axId(set, false)) + val('axId', axId(set, true)) + (deep ? val('axId', 9) : '')
    const gapDepth = solid3d ? val('gapDepth', Math.min(500, u16(three!.b, 10))) : ''
    const three3 = solid3d ? '3DChart' : 'Chart'
    switch (kind) {
      case 'bar':
        return (
          `<c:bar${three3}>${val('barDir', f & 1 ? 'bar' : 'col')}${val('grouping', grouping)}${vary}${sers}${val('gapWidth', Math.min(500, u16(rec.b, 2)))}` +
          // (the overlap has the opposite sign of DrawingML's: stacked charts Excel saved have -100 here, as in Apache POI's
          // external_name.xls and 50939.xls, though the table in [MS-XLS] 2.4.15 reads the other way)
          `${solid3d ? gapDepth : val('overlap', Math.max(-100, Math.min(100, -i16(rec.b, 0))) || 0)}${ids}</c:bar${three3}>`
        )
      case 'line': {
        const drop = lineElement('dropLines', lines(g, 0))
        if (solid3d) return `<c:line3DChart>${val('grouping', grouping)}${vary}${sers}${drop}${gapDepth}${ids}</c:line3DChart>`
        // a drop bar record for the up bars, one for the down bars, each before its fill and line
        const bars = kids(g, C.DropBar)
        const upDown = bars.length
          ? `<c:upDownBars>${val('gapWidth', Math.min(500, u16(bars[0].b, 0)))}<c:upBars>${shapeXml(bars[0])}</c:upBars><c:downBars>${shapeXml(bars[1])}</c:downBars></c:upDownBars>`
          : ''
        return `<c:lineChart>${val('grouping', grouping)}${vary}${sers}${drop}${lineElement('hiLowLines', lines(g, 1))}${upDown}${val('marker', 1)}${ids}</c:lineChart>`
      }
      case 'area':
        return `<c:area${three3}>${val('grouping', grouping)}${vary}${sers}${lineElement('dropLines', lines(g, 0))}${gapDepth}${ids}</c:area${three3}>`
      case 'pie':
        return solid3d
          ? `<c:pie3DChart>${vary}${sers}</c:pie3DChart>`
          : `<c:pieChart>${vary}${sers}${val('firstSliceAng', Math.min(360, u16(rec.b, 0)))}</c:pieChart>`
      case 'doughnut':
        return `<c:doughnutChart>${vary}${sers}${val('firstSliceAng', Math.min(360, u16(rec.b, 0)))}${val('holeSize', Math.max(10, Math.min(90, u16(rec.b, 2))))}</c:doughnutChart>`
      case 'ofPie': {
        const b = rec.b
        const how = u16(b, 2)
        // fAutoSplit: nothing is said
        const at = how === 1 ? f64(b, 12) : u16(b, how === 2 ? 6 : 4)
        const split = b[1] ? '' : val('splitType', ['pos', 'val', 'percent', 'cust'][how] ?? 'pos') + (how < 3 && Number.isFinite(at) ? val('splitPos', at) : '')
        const custom = kid(g, C.BopPopCustom)?.b
        let named = ''
        if (!b[1] && how === 3 && custom) {
          for (let p = 0; p < Math.min(u16(custom, 0), (custom.length - 2) * 8, 4096); p++) if (custom[2 + (p >> 3)] & (1 << (p & 7))) named += val('secondPiePt', p)
        }
        return (
          `<c:ofPieChart>${val('ofPieType', b[0] === 2 ? 'bar' : 'pie')}${vary}${sers}${val('gapWidth', Math.min(500, u16(b, 10)))}${split}` +
          `${named ? `<c:custSplit>${named}</c:custSplit>` : ''}${val('secondPieSize', Math.max(5, Math.min(200, u16(b, 8))))}${lineElement('serLines', lines(g, 2))}</c:ofPieChart>`
        )
      }
      case 'scatter':
        return `<c:scatterChart>${val('scatterStyle', 'lineMarker')}${vary}${sers}${ids}</c:scatterChart>`
      case 'bubble':
        return (
          `<c:bubbleChart>${vary}${sers}${val('bubbleScale', Math.min(300, u16(rec.b, 0)))}${flag('showNegBubbles', !!(u16(rec.b, 4) & 2))}` +
          `${val('sizeRepresents', u16(rec.b, 2) === 2 ? 'w' : 'area')}${ids}</c:bubbleChart>`
        )
      case 'radar':
        return `<c:radarChart>${val('radarStyle', filled ? 'filled' : 'marker')}${vary}${sers}${ids}</c:radarChart>`
    }
  })
  const title = titleXml(chart, 1)
  if (!plots.some(Boolean)) return emptyChartXml(title)

  const TICKS = ['none', 'in', 'out', 'cross']
  const LABELS = ['none', 'low', 'high', 'nextTo']
  const axisXml = (set: number, value: boolean): string => {
    const parent = parents[set]
    const { x, across, deep } = used.get(set)!
    const find = (type: number) => kids(parent, C.Axis).find((a) => u16(a.b, 0) === type)
    const ax = find(value ? 1 : 0)
    // the category axis of a scatter or bubble chart is a value axis too
    const xRange = x ? kid(find(0), C.ValueRange)?.b : undefined
    const range = x && !value ? xRange : kid(find(1), C.ValueRange)?.b
    const cats = x ? undefined : kid(find(0), C.CatSerRange)?.b
    const rf = range ? u16(range, 40) : 0x1f
    const cf = cats ? u16(cats, 6) : 1
    const ext = x ? undefined : kid(find(0), C.AxcExt)?.b
    const log = !!(rf & 0x20)
    // AxcExt of a date axis: fDateAxis 0x10, with its bounds and units where they are not automatic
    const flags = ext && ext.length >= 18 ? u16(ext, 16) : 0
    const date = !value && !!(flags & 0x10)
    const numeric = value || x
    const dated = (at: number) => axisSerial(u16(ext!, at), u16(ext!, 12), env.date1904)
    // a logarithmic axis has its bounds as exponents (not checked on a file Excel made: none was found with one)
    const num = (tag: string, i: number) => {
      const v = log ? 10 ** f64(range!, i * 8) : f64(range!, i * 8)
      // a unit must be above 0
      return Number.isFinite(v) && !(tag.endsWith('Unit') && v <= 0) ? val(tag, v) : ''
    }
    // the lines of the axis: 0 its own, 1 major gridlines, each before its format
    const line = (id: number) => {
      const at = ax?.kids.findIndex((n) => n.type === C.AxisLine && u16(n.b, 0) === id) ?? -1
      return at < 0 ? undefined : ax!.kids[at + 1]?.type === C.LineFormat ? ax!.kids[at + 1] : undefined
    }
    const own = line(0)
    // fAxisOn off means no axis at all: an axis whose line is "None" but still has labels keeps the bit on (POI's external_name.xls)
    const deleted = !ax || (!!own && !(u16(own.b, 8) & 4))
    const grid = line(1)
    const tick = kid(ax, C.Tick)?.b
    const side = value !== across ? (set ? 'r' : 'l') : set ? 't' : 'b'
    const scaling = numeric
      ? (log ? val('logBase', 10) : '') + val('orientation', rf & 0x40 ? 'maxMin' : 'minMax') + (rf & 2 ? '' : num('max', 1)) + (rf & 1 ? '' : num('min', 0))
      : val('orientation', cf & 4 ? 'maxMin' : 'minMax') +
        (date && !(flags & 2) ? val('max', dated(2)) : '') + (date && !(flags & 1) ? val('min', dated(0)) : '')
    // where this axis crosses the other one is with the other one
    const other = x ? (value ? xRange : kid(find(1), C.ValueRange)?.b) : range
    const of = other ? u16(other, 40) : 0x1f
    const at = (b: Uint8Array) => (of & 0x20 ? 10 ** f64(b, 32) : f64(b, 32))
    const crosses =
      value && !x
        ? cf & 2 ? val('crosses', 'max')
          // on a date axis the place is a date, AxcExt's; else a category's number
          : flags & 0x10 ? (flags & 0x40 ? val('crosses', 'autoZero') : val('crossesAt', dated(14)))
          : cats && u16(cats, 0) > 1 ? val('crossesAt', u16(cats, 0)) : val('crosses', 'autoZero')
        : of & 0x80 ? val('crosses', 'max') : of & 0x10 || !other || !Number.isFinite(at(other)) ? val('crosses', 'autoZero') : val('crossesAt', at(other))
    const fmt = kid(ax, C.IFmt)
    const format = fmt && env.format(u16(fmt.b, 0))
    // Excel's limit; a longer one, written into every chart that names it, would make a small file huge
    const code = format && format.length <= 255 ? format : undefined
    const lineShape = own ? `<c:spPr>${lineXml(own, '')}</c:spPr>` : ''
    const skip = (tag: string, n: number) => (n > 1 ? val(tag, n) : '')
    const tag = numeric ? 'valAx' : date ? 'dateAx' : 'catAx'
    const UNIT = ['days', 'months', 'years']
    const unit = (name: string, at: number, auto: number) => (flags & auto || !u16(ext!, at) ? '' : val(name, u16(ext!, at)))
    const tail = numeric
      ? val('crossBetween', x || !(cf & 1) ? 'midCat' : 'between') + (rf & 4 ? '' : num('majorUnit', 2)) + (rf & 8 ? '' : num('minorUnit', 3))
      : date
        ? flag('auto', !!(flags & 0x80)) + val('lblOffset', 100) + (flags & 0x20 ? '' : val('baseTimeUnit', UNIT[u16(ext!, 12)] ?? 'days')) +
          (flags & 4 ? '' : unit('majorUnit', 4, 4) + val('majorTimeUnit', UNIT[u16(ext!, 6)] ?? 'days'))
        : // without fAutoDate Excel must not turn a text axis of dates into a date axis (bars one day wide)
          flag('auto', !ext || !!(flags & 0x80)) + val('lblAlgn', 'ctr') + val('lblOffset', 100) + (cats ? skip('tickLblSkip', u16(cats, 2)) + skip('tickMarkSkip', u16(cats, 4)) : '') + val('noMultiLvlLbl', 0)
    const depth = !value && deep
      ? `<c:serAx>${val('axId', 9)}<c:scaling>${val('orientation', 'minMax')}</c:scaling>${val('delete', 1)}${val('axPos', 'b')}${val('crossAx', axId(set, true))}</c:serAx>`
      : ''
    return (
      `<c:${tag}>${val('axId', axId(set, value))}<c:scaling>${scaling}</c:scaling>${flag('delete', deleted)}${val('axPos', side)}` +
      (grid ? `<c:majorGridlines><c:spPr>${lineXml(grid, '')}</c:spPr></c:majorGridlines>` : '') +
      (deleted ? '' : titleXml(parent, value ? 2 : 3)) +
      `<c:numFmt formatCode="${escAttr(code ?? 'General')}" sourceLinked="${code ? 0 : 1}"/>` +
      val('majorTickMark', TICKS[tick?.[0] ?? 2] ?? 'out') + val('minorTickMark', TICKS[tick?.[1] ?? 0] ?? 'none') + val('tickLblPos', LABELS[tick?.[2] ?? 3] ?? 'nextTo') +
      lineShape + textLook(ax) + val('crossAx', axId(set, !value)) + crosses + tail + `</c:${tag}>` + depth
    )
  }

  const legend = groups.map(({ g }) => kid(g, C.Legend)).find(Boolean)
  // [MS-XLS] 2.4.152 says to ignore byte 16 and the place (for Pos and CrtLayout12), but Excel writes them (POI's
  // 34775.xls, SimpleChart.xls), and in florida_data.ashx.xls CrtLayout12 says right for a legend at the top
  const legendXml = (l: Node) => {
    let pos = ['b', 'tr', 't', 'r', 'l'][l.b[16]]
    if (!pos) {
      // placed freely, as Excel 2007+ writes every legend: the edge it is nearest to (in 1/4000 of the chart)
      const [x, y, w, h] = [0, 4, 8, 12].map((o) => u32(l.b, o))
      const gaps: [string, number][] = [['r', 4000 - x - w], ['l', x], ['t', y], ['b', 4000 - y - h]]
      pos = gaps.reduce((a, b) => (b[1] < a[1] ? b : a))[0]
    }
    return `<c:legend>${val('legendPos', pos)}${val('overlay', 0)}${shapeXml(kid(l, C.Frame))}${textLook(kid(l, C.Text))}</c:legend>`
  }

  const props = kid(chart, C.ShtProps)?.b
  // the plot area's frame follows its PlotArea record
  const plotAt = parents[0].kids.findIndex((n) => n.type === C.PlotArea)
  const plotFrame = plotAt < 0 ? undefined : parents[0].kids.slice(plotAt).find((n) => n.type === C.Frame)
  const sets = [...used.keys()].sort()
  // a depth axis follows the other two
  const axesXml = sets.map((set) => {
    const cat = axisXml(set, false)
    const depth = cat.indexOf('<c:serAx>')
    return depth < 0 ? cat + axisXml(set, true) : cat.slice(0, depth) + axisXml(set, true) + cat.slice(depth)
  })
  return chartSpace(
    `${title}${flag('autoTitleDeleted', !title)}${view ?? ''}<c:plotArea><c:layout/>${plots.join('')}${axesXml.join('')}${shapeXml(plotFrame)}</c:plotArea>` +
      `${legend ? legendXml(legend) : ''}${flag('plotVisOnly', !props || !!(u16(props, 0) & 2))}${val('dispBlanksAs', ['gap', 'zero', 'span'][props?.[2] ?? 0] ?? 'gap')}`,
    shapeXml(kid(chart, C.Frame), solid('FFFFFF')),
  )
}

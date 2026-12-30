/**
 * Sparklines: a small chart in a cell (`x14:sparklineGroups`). Here what one looks like in a box, the same for the grid,
 * the web page and the PDF; what they are of is read in sparkline-read.ts.
 */

export interface SparklineStyle {
  /** `stacked`: win / loss */
  type: 'line' | 'column' | 'stacked'
  markers?: boolean
  high?: boolean
  low?: boolean
  first?: boolean
  last?: boolean
  negative?: boolean
  /** the horizontal axis is drawn, where the values cross zero */
  axis?: boolean
  rtl?: boolean
  /** an empty cell breaks a line, or is passed over (an empty cell shown as zero is a value) */
  span?: boolean
  /** of the line, px */
  width: number
  colors: { series: string; negative: string; axis: string; markers: string; first: string; last: string; high: string; low: string }
}

export interface Sparkline {
  /** the cell it is in */
  r: number
  c: number
  /** its group's style: an index into `styles` */
  s: number
  /** null: an empty cell, or one with no number */
  values: (number | null)[]
  /** on a date axis, the place of each value among `slots`; else they follow each other */
  x?: number[]
  slots: number
  /** what the bottom and the top of the cell stand for: its own, its group's or ones set by hand */
  min: number
  max: number
}

export interface SheetSparklines {
  styles: SparklineStyle[]
  list: Sparkline[]
}

export type SparklineShape =
  | { t: 'rect'; x: number; y: number; w: number; h: number; color: string }
  | { t: 'line'; points: [number, number][]; width: number; color: string }

/** what is drawn of a sparkline in a box of `w` × `h` px */
export function sparklineShapes(s: Sparkline, style: SparklineStyle, w: number, h: number): SparklineShape[] {
  const out: SparklineShape[] = []
  const { values, slots } = s
  const { colors, type } = style
  let { min, max } = s
  // (columns that are all alike have no scale of their own: they stand on zero, as tall as the cell)
  if (type === 'column' && !(max > min)) (min = Math.min(0, min)), (max = Math.max(0, max))
  const numbers = values.filter((v): v is number => v !== null)
  if (!numbers.length || w < 4 || h < 4) return out
  const least = numbers.reduce((a, b) => Math.min(a, b))
  const most = numbers.reduce((a, b) => Math.max(a, b))
  /** a point's own color, where the style marks it: what is said later wins */
  const marked = (v: number, i: number) => {
    let color: string | undefined
    if (style.negative && v < 0) color = colors.negative
    if (style.first && i === 0) color = colors.first
    if (style.last && i === values.length - 1) color = colors.last
    if (style.high && v === most) color = colors.high
    if (style.low && v === least) color = colors.low
    return color
  }
  const dot = Math.max(1.5, style.width * 1.25)
  const pad = type === 'line' ? dot + 0.5 : 1
  const tall = Math.max(0, h - 2 * pad)
  // (by halves: the distance between the largest and the smallest numbers there are is none)
  const y = (v: number) => (max > min ? pad + ((max / 2 - Math.min(max, Math.max(min, v)) / 2) / (max / 2 - min / 2)) * tall : h / 2)
  const flip = (x: number) => (style.rtl ? w - x : x)
  const slot = (i: number) => s.x?.[i] ?? i
  const axis = (at: number) => style.axis && out.push({ t: 'line', points: [[pad, at], [w - pad, at]], width: 1, color: colors.axis })

  if (type === 'line') {
    const x = (i: number) => flip(slots > 1 ? pad + (slot(i) / (slots - 1)) * (w - 2 * pad) : w / 2)
    if (min < 0 && max > 0) axis(y(0))
    let points: [number, number][] = []
    const end = () => {
      if (points.length > 1) out.push({ t: 'line', points, width: style.width, color: colors.series })
      points = []
    }
    values.forEach((v, i) => {
      if (v !== null) points.push([x(i), y(v)])
      else if (!style.span) end()
    })
    end()
    values.forEach((v, i) => {
      if (v === null) return
      // (a value with no neighbour has no line: it is shown as its point)
      const alone = !style.span && (values[i - 1] ?? null) === null && (values[i + 1] ?? null) === null
      const color = marked(v, i) ?? (style.markers ? colors.markers : alone ? colors.series : undefined)
      if (color) out.push({ t: 'rect', x: x(i) - dot, y: y(v) - dot, w: 2 * dot, h: 2 * dot, color })
    })
    return out
  }

  const step = (w - 2 * pad) / Math.max(1, slots)
  const wide = Math.max(1, step * 0.75)
  // columns stand on zero; where all are on one side of it, on the end of the scale that is nearest to it
  const base = type === 'stacked' ? h / 2 : y(Math.min(max, Math.max(min, 0)))
  if (type === 'stacked' || (min < 0 && max > 0)) axis(base)
  values.forEach((v, i) => {
    if (v === null || (type === 'stacked' && v === 0)) return
    const left = flip(pad + (slot(i) + 0.5) * step) - wide / 2
    const at = type === 'stacked' ? (v > 0 ? pad : h - pad) : y(v)
    // (the least of a column sparkline, which stands on it, still shows)
    const size = Math.max(Math.abs(at - base), 2)
    const top = at < base || (at === base && v >= 0) ? base - size : base
    out.push({ t: 'rect', x: left, y: top, w: wide, h: size, color: marked(v, i) ?? colors.series })
  })
  return out
}

const n = (v: number) => Math.round(v * 100) / 100

export function sparklineSvg(s: Sparkline, style: SparklineStyle, w: number, h: number): string {
  const body = sparklineShapes(s, style, w, h)
    .map((p) =>
      p.t === 'rect'
        ? `<rect x="${n(p.x)}" y="${n(p.y)}" width="${n(p.w)}" height="${n(p.h)}" fill="${p.color}"/>`
        : `<polyline points="${p.points.map(([x, y]) => `${n(x)},${n(y)}`).join(' ')}" fill="none" stroke="${p.color}" stroke-width="${n(p.width)}" stroke-linejoin="round"/>`,
    )
    .join('')
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${n(w)}" height="${n(h)}" viewBox="0 0 ${n(w)} ${n(h)}" preserveAspectRatio="none">${body}</svg>`
}

export const sparklineUrl = (s: Sparkline, style: SparklineStyle, w: number, h: number) => `data:image/svg+xml,${encodeURIComponent(sparklineSvg(s, style, w, h))}`

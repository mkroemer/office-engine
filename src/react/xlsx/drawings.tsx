import { memo, useEffect, useMemo, useRef, useState, type CSSProperties, type ReactNode } from 'react'
import type { DocumentClient } from '../../core/worker/client'
import { chartUrl, releaseChart } from '../common/chart'
import type { SheetDrawing } from '../../core/xlsx/drawings'
import { collapsed, sheetPicture, sheetShapes } from '../../core/xlsx/drawing-el'
import { DiagramView, PicView } from '../pptx/Slide'
import { MAX_COL, MAX_ROWS } from '../../core/xlsx/limits'
import { Icon } from '../edit/Toolbar'
import { useStrings, type Strings } from '../strings'
import type { Axis } from './axis'

/** a sheet's drawing with its picture's object URL, where the browser can draw it */
export interface ShownDrawing extends SheetDrawing {
  url?: string
}

/** Edits re-read the charts this long after they rest: the values come from the edited cells. */
const REREAD_MS = 300

/**
 * Something read of the sheet shown: read again when another sheet is shown and after edits (`edits` counts them), so
 * that it follows the cells; `release` is told of what is replaced or left.
 */
export function useSheetRead<T>(sheet: number, edits: number, client: DocumentClient, read: () => Promise<T>, empty: T, release?: (old: T) => void): T {
  const [value, setValue] = useState<T>(empty)
  const shown = useRef(empty)
  const take = (live: () => boolean) =>
    read()
      .then((next) => {
        if (!live()) return
        release?.(shown.current)
        shown.current = next
        setValue(next)
      })
      .catch((e: Error) => console.warn('[office-engine] not read:', e.message))
  useEffect(() => {
    let live = true
    setValue(empty)
    void take(() => live)
    return () => {
      live = false
    }
  }, [client, sheet]) // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    if (!edits) return
    let live = true
    const timer = setTimeout(() => void take(() => live), REREAD_MS)
    return () => {
      live = false
      clearTimeout(timer)
    }
  }, [edits]) // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => () => release?.(shown.current), []) // eslint-disable-line react-hooks/exhaustive-deps
  return value
}

const NONE: ShownDrawing[] = []

/** the drawings of the sheet, each picture with its object URL */
export async function readDrawings(client: DocumentClient, sheet: number): Promise<ShownDrawing[]> {
  const drawings = await client.call('xlsx.drawings', sheet)
  return Promise.all(drawings.map(async (d): Promise<ShownDrawing> => ({ ...d, url: d.target ? await client.mediaUrl(d.target).catch(() => undefined) : undefined })))
}

/** The pictures, charts and shapes of the sheet (`xlsx.drawings`) */
export function useSheetDrawings(client: DocumentClient, sheet: number, edits = 0): ShownDrawing[] {
  return useSheetRead(
    sheet,
    edits,
    client,
    () => readDrawings(client, sheet),
    NONE,
    releaseCharts,
  )
}

function releaseCharts(list: ShownDrawing[]) {
  for (const d of list) {
    releaseChart(d.model)
    for (const el of d.els ?? []) if (el.t === 'chart') releaseChart(el.model)
  }
}

/** shapes, a text box or a group at its place; drawn again only when it was read again or has another size */
const Shapes = memo(
  function Shapes({ d, style, client }: { d: ShownDrawing; style: CSSProperties & { width: number; height: number }; client: DocumentClient }) {
    const el = useMemo(() => sheetShapes(d, style.width, style.height), [d, style.width, style.height])
    return (
      <div className="de-xl-shapes" style={style}>
        <DiagramView el={el} client={client} live />
      </div>
    )
  },
  (a, b) => a.d === b.d && a.client === b.client && samePlace(a.style, b.style),
)

/** whether two places are one: every side either of them names is compared */
function samePlace(a: CSSProperties, b: CSSProperties): boolean {
  return Object.keys({ ...a, ...b }).every((k) => a[k as keyof CSSProperties] === b[k as keyof CSSProperties])
}

/** where something lies on a sheet */
export type Placed = Pick<SheetDrawing, 'from' | 'to' | 'at' | 'size' | 'flat'>

/**
 * Where a drawing lies on the sheet, px from its top left: anchored to cells it moves and grows with their rows and
 * columns (a hidden one is 0 wide); given by a size it keeps that size.
 */
export function drawingBox<D extends Placed>(d: D, cols: Axis, rows: Axis): { x: number; y: number; w: number; h: number } | null {
  let x: number
  let y: number
  if (d.from) {
    x = cols.pos(d.from.c) + d.from.dx
    y = rows.pos(d.from.r) + d.from.dy
  } else if (d.at) {
    x = d.at.x
    y = d.at.y
  } else return null
  const w = d.to ? cols.pos(d.to.c) + d.to.dx - x : (d.size?.w ?? 0)
  const h = d.to ? rows.pos(d.to.r) + d.to.dy - y : (d.size?.h ?? 0)
  if (collapsed(d, (r) => rows.size(r), (c) => cols.size(c))) return null
  return (w >= 2 && h >= 2) || (d.flat && w >= 0 && h >= 0 && (w >= 2 || h >= 2)) ? { x, y, w, h } : null
}

/** How many rows and columns the sheet needs to reach every drawing (a drawing given by a size taken over default-sized cells) */
export function drawingExtent<D extends Placed>(list: D[], cols: Axis, rows: Axis): { rows: number; cols: number } {
  let r = 0
  let c = 0
  for (const d of list) {
    const end = d.to ?? (d.from && d.size ? { c: d.from.c + Math.ceil(d.size.w / cols.def), r: d.from.r + Math.ceil(d.size.h / rows.def) } : undefined)
    const fromAt = !end && d.at && d.size ? { c: Math.ceil((d.at.x + d.size.w) / cols.def), r: Math.ceil((d.at.y + d.size.h) / rows.def) } : undefined
    const e = end ?? fromAt
    if (e && Number.isFinite(e.r) && Number.isFinite(e.c)) {
      // Sizes/absolute positions are in pixels and can span many default-sized cells. Only this
      // OOXML drawing contribution is bounded; the sheet's CSV row count and Axis stay unrestricted.
      r = Math.max(r, Math.min(MAX_ROWS, e.r + 1))
      c = Math.max(c, Math.min(MAX_COL, e.c + 1))
    }
  }
  return { rows: r, cols: c }
}

/**
 * A drawing as shown: the picture itself, a chart drawn at its size, or a box of its size saying what is there (a chart
 * of a kind not drawn or that could not be drawn, a picture the browser cannot draw).
 */
export function drawingEl(key: string, d: ShownDrawing, style: CSSProperties & { width: number; height: number }, strings: Strings, client?: DocumentClient): ReactNode {
  if (d.els && client) return <Shapes key={key} d={d} style={style} client={client} />
  // (turned, mirrored, cut or outlined: as a slide draws such a picture)
  if (d.url && d.look && client)
    return (
      <div key={key} className="de-xl-pic" style={style}>
        <PicView el={sheetPicture(d, style.width, style.height)} client={client} live />
      </div>
    )
  if (d.url) return <img key={key} className="de-xl-pic" src={d.url} alt={d.title} style={style} draggable={false} />
  const t = strings.xlsx.drawings
  const drawn = d.model && chartUrl(d.model, style.width, style.height)
  if (drawn) return <img key={key} className="de-xl-pic de-xl-chart" src={drawn} alt={d.alt || d.title || t.chart} style={style} draggable={false} />
  const chart = d.chart ?? ''
  const what = d.kind === 'chart' ? (Object.hasOwn(t.charts, chart) ? t.charts[chart as keyof typeof t.charts] : t.chart) : t.picture
  return (
    <div key={key} className="de-xl-drawing" style={style} title={[what, d.title].filter(Boolean).join(': ')} role="img" aria-label={[what, d.title].filter(Boolean).join(': ')}>
      <Icon name={d.kind === 'chart' ? 'chart' : 'image'} size={24} />
      <strong>{what}</strong>
      {d.title && <span>{d.title}</span>}
    </div>
  )
}

/**
 * A drawing of a page that is printed or downloaded. As an element it holds the drawing while the page is mounted: a
 * chart's picture is let go with its model (`chartUrl`), which may be collected once nothing else holds it.
 */
export function PrintedDrawing({ d, style, client }: { d: ShownDrawing; style: CSSProperties & { width: number; height: number }; client?: DocumentClient }) {
  // (the page is taken down: its charts' pictures are let go now, not whenever their models are collected)
  useEffect(() => () => releaseCharts([d]), [d])
  return drawingEl('d', d, style, useStrings(), client)
}

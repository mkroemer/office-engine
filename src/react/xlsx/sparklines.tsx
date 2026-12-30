import type { CSSProperties, ReactNode } from 'react'
import type { DocumentClient } from '../../core/worker/client'
import { sparklineUrl, type Sparkline, type SheetSparklines } from '../../core/xlsx/sparkline'
import type { Strings } from '../strings'
import { useSheetRead } from './drawings'

export interface ShownSparklines {
  styles: SheetSparklines['styles']
  /** by row, then column */
  rows: Map<number, Map<number, Sparkline>>
  list: Sparkline[]
}

/** (one object for every sheet without any: nothing is drawn anew for what has not changed) */
const NONE: ShownSparklines = { styles: [], list: [], rows: new Map() }

export function byCell({ styles, list }: SheetSparklines): ShownSparklines {
  if (!list.length) return NONE
  const rows: ShownSparklines['rows'] = new Map()
  for (const s of list) {
    let row = rows.get(s.r)
    if (!row) rows.set(s.r, (row = new Map()))
    row.set(s.c, s)
  }
  return { styles, list, rows }
}

/** The sparklines of the sheet (`xlsx.sparklines`) */
export function useSheetSparklines(client: DocumentClient, sheet: number, edits = 0): ShownSparklines {
  return useSheetRead(sheet, edits, client, async () => byCell(await client.call('xlsx.sparklines', sheet)), NONE)
}

// (scrolling draws the same ones again and again)
const urls = new WeakMap<Sparkline, { w: number; h: number; url: string }>()

/** the picture of a sparkline in a box of `style`'s size */
export function sparklineEl(s: Sparkline, all: ShownSparklines, style: CSSProperties & { width: number; height: number }, strings: Strings): ReactNode {
  let had = urls.get(s)
  if (!had || had.w !== style.width || had.h !== style.height) urls.set(s, (had = { w: style.width, h: style.height, url: sparklineUrl(s, all.styles[s.s], style.width, style.height) }))
  return <img key={`spark${s.r}:${s.c}`} className="de-xl-spark" src={had.url} alt={strings.xlsx.drawings.sparkline} style={{ position: 'absolute', ...style }} draggable={false} />
}

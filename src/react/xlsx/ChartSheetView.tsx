import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import type { DocumentClient } from '../../core/worker/client'
import type { SheetDrawing } from '../../core/xlsx/drawings'
import type { ChartSheetInfo } from '../../core/xlsx/types'
import { releaseChart } from '../common/chart'
import { useSize } from '../common/hooks'
import { useViewer } from '../common/Slots'
import { useViewCommands } from '../controller'
import type { Printable } from '../file/print'
import { useStrings } from '../strings'
import { drawingEl, PrintedDrawing } from './drawings'

/** the size a chart sheet is printed at, on a page lying on its side */
const PRINT_W = 960
const PRINT_H = 640

/** how long a change of the data waits for the next one, before the chart is read again */
const SETTLED = 150

interface ChartSheetProps {
  client: DocumentClient
  sheet: ChartSheetInfo
  edits: number
  goto: (id: string) => void
  /** Ctrl+PageDown (1), Ctrl+PageUp (-1): the next, the previous tab */
  turnTab: (d: 1 | -1) => void
  takeFocus: (el: HTMLElement | null) => void
}

/** A chart sheet: its one chart at the size of the view, to be read only. It is read when shown, and again after each change (`edits`). */
export function ChartSheetView({ client, sheet, edits, goto, turnTab, takeFocus }: ChartSheetProps) {
  const strings = useStrings()
  const { ctl } = useViewer()
  // (a host's list of sheets leads back to them; nothing else of the grid's commands works here)
  useViewCommands(ctl, { goto })
  const [chart, setChart] = useState<SheetDrawing | null>()
  const shown = useRef<SheetDrawing | null>(undefined)
  useEffect(() => {
    let live = true
    // (the chart shown stays until the one read anew is here)
    const timer = setTimeout(
      () =>
        client.call('xlsx.chartSheet', sheet.path).then(
          (d) => {
            if (!live) return releaseChart(d?.model)
            const was = shown.current
            setChart((shown.current = d))
            if (was?.model !== d?.model) releaseChart(was?.model)
          },
          (e: Error) => {
            console.warn('[office-engine] chart sheet not read:', e.message)
            if (live && shown.current === undefined) setChart(null)
          },
        ),
      shown.current === undefined ? 0 : SETTLED,
    )
    return () => {
      live = false
      clearTimeout(timer)
    }
  }, [client, sheet.path, edits])
  useEffect(() => () => releaseChart(shown.current?.model), [])
  const [box, size] = useSize<HTMLDivElement>()
  useLayoutEffect(() => takeFocus(box.current), []) // eslint-disable-line react-hooks/exhaustive-deps
  const style = { width: Math.max(0, size.w - 32), height: Math.max(0, size.h - 32) }
  return (
    <div
      ref={box}
      className="de-xl-chartsheet"
      role="tabpanel"
      aria-label={sheet.name}
      tabIndex={0}
      onKeyDown={(e) => {
        if (!e.ctrlKey || e.metaKey || e.shiftKey || (e.key !== 'PageDown' && e.key !== 'PageUp')) return
        e.preventDefault()
        turnTab(e.key === 'PageDown' ? 1 : -1)
      }}
    >
      {chart !== undefined && style.width > 1 && style.height > 1 && drawingEl(sheet.path, chart ?? { kind: 'chart', title: sheet.name }, style, strings)}
    </div>
  )
}

/** what printing a chart sheet prints */
export async function chartPrintable(client: DocumentClient, sheet: ChartSheetInfo): Promise<Printable> {
  const chart = await client.call('xlsx.chartSheet', sheet.path)
  const style = { width: PRINT_W, height: PRINT_H }
  return { node: <PrintedDrawing d={chart ?? { kind: 'chart', title: sheet.name }} style={style} />, size: 'landscape', margin: '12mm' }
}

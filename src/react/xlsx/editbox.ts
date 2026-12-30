import { useState } from 'react'
import { useIsoLayoutEffect } from '../common/hooks'

/** a box on the grid, in its pixels */
type Box = { x: number; y: number; w: number; h: number }

/** lines the editor of a cell has at least, when its text needs them: near the lower edge it goes up for them */
const LEAST = 5
/** the width goes by steps: not another layout of the sheet for each letter */
const STEP = 16

/**
 * The place of the editor of a cell: over the cell (`cell`), as wide as its longest line up to the right edge of the
 * grid (`room`), then as high as the lines its text is broken into, down to the lower edge; past that it scrolls. The
 * text is laid out in `ruler`, an element with the editor's look, before anything is painted. `cell` null: no editor.
 */
export function useEditBox(ruler: React.RefObject<HTMLElement | null>, text: string, cell: Box | null, room: { w: number; h: number }) {
  const [fit, setFit] = useState({ w: 0, h: 0, line: 0 })
  const least = cell ? cell.w + 2 : 0
  const most = cell ? Math.max(least, room.w - cell.x + 1) : 0
  useIsoLayoutEffect(() => {
    const el = ruler.current
    if (!el || !cell) return
    // (a line break at the end begins a line, as in a text field)
    el.textContent = text + '\u200b'
    el.style.width = 'max-content'
    const need = el.offsetWidth + 2
    const w = need <= least ? least : Math.min(most, Math.ceil(need / STEP) * STEP)
    el.style.width = `${w}px`
    const h = el.offsetHeight
    const line = parseFloat(getComputedStyle(el).lineHeight) || 18
    el.textContent = ''
    setFit((f) => (f.w === w && f.h === h && f.line === line ? f : { w, h, line }))
  }, [text, least, most, !cell]) // eslint-disable-line react-hooks/exhaustive-deps
  if (!cell) return undefined
  // (one line is in the cell's own box, however closely it fits)
  const h = fit.h - 2 <= cell.h + 2 ? cell.h + 2 : fit.h
  const below = room.h - cell.y + 1
  // (a cell scrolled out below keeps its editor out of view)
  const tall = Math.max(cell.h + 2, Math.min(h, below > 0 ? Math.max(below, LEAST * fit.line) : h))
  const up = below > 0 ? Math.max(0, tall - Math.max(below, cell.h + 2)) : 0
  return { left: cell.x - 1, top: cell.y - 1 - up, width: Math.max(least, Math.min(most, fit.w)), height: tall, scrolls: tall < h }
}

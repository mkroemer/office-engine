/** Turned and stacked text of a cell, as the grid and the web page of a sheet set it */
import type { CSSProperties } from 'react'

/**
 * text rotation (OOXML degrees, + = counter-clockwise, 255 = stacked). Tilted text of `width` px, `line` px high, takes
 * the room in its cell that it has turned: turned about the middle of its line alone, half of it would hang out
 */
export function rotated(rot: number, width: () => number, line: number): CSSProperties {
  if (rot === 255) return { writingMode: 'vertical-rl', textOrientation: 'upright', whiteSpace: 'nowrap' }
  if (rot === 90) return { writingMode: 'vertical-rl', transform: 'rotate(180deg)', whiteSpace: 'nowrap' }
  if (rot === -90) return { writingMode: 'vertical-rl', whiteSpace: 'nowrap' }
  const a = (Math.abs(rot) * Math.PI) / 180
  const [sin, cos, w] = [Math.sin(a), Math.cos(a), width()]
  return { display: 'inline-block', flex: 'none', transform: `rotate(${-rot}deg)`, whiteSpace: 'nowrap', margin: `${(w * sin + line * cos - line) / 2}px ${(w * cos + line * sin - w) / 2}px` }
}

/**
 * Tilted text, as Excel draws it: from the bottom left corner of its cell upwards (from the top left one downwards),
 * out over the cells to the right. `line` is the height of a line of it.
 */
export function tilted(rot: number, line: number): CSSProperties {
  const up = rot > 0
  return {
    display: 'inline-block', flex: 'none', whiteSpace: 'nowrap', transform: `rotate(${-rot}deg)`, transformOrigin: up ? 'left bottom' : 'left top',
    alignSelf: up ? 'flex-end' : 'flex-start', marginLeft: Math.ceil(line * Math.sin((Math.abs(rot) * Math.PI) / 180)),
  }
}

import { isApple, keyOf, type KeyPress } from '../common/keys'

/** what a key press of Excel asks for, beside those the grid has always had */
export type SheetCommand =
  | { numFmt: string }
  | { rows: 'hideRows' | 'unhideRows' | 'hideCols' | 'unhideCols' | 'rowAbove' | 'colLeft' | 'delRow' | 'delCol' }
  | { do: 'addSheet' | 'formatCells' | 'showFormulas' | 'showActive' | 'screenLeft' | 'screenRight' }

/** Ctrl+Shift and a digit: the formats of the toolbar's list where it has them */
const FORMATS: Record<string, string> = { 1: '#,##0.00', 2: 'h:mm AM/PM', 3: 'd-mmm-yy', 4: '"$"#,##0.00', 5: '0%', 6: '0.00E+00' }

/**
 * The command of a key press on the grid (undefined: none of these); only the exact combination. They are on Control on
 * a Mac too, as in Excel there (Cmd+Shift+3, 4 and 5 take pictures of the screen).
 * `whole`: the selection is whole rows or columns. Ctrl+- and Ctrl+Shift+= delete and insert those; with other cells
 * selected they stay the browser's zoom, as no cells are moved aside here.
 */
export function sheetCommand(e: KeyPress & { shiftKey: boolean }, whole?: string): SheetCommand | undefined {
  const { ctrlKey: ctrl, metaKey: meta, altKey: alt, shiftKey: shift } = e
  if (e.key === 'F11') return shift && !ctrl && !meta && !alt ? { do: 'addSheet' } : undefined
  if (e.key === 'PageDown' || e.key === 'PageUp') return alt && !ctrl && !meta && !shift ? { do: e.key === 'PageDown' ? 'screenRight' : 'screenLeft' } : undefined
  if (alt) return undefined
  if (e.key === 'Backspace') return !shift && ctrl !== meta && (ctrl || isApple()) ? { do: 'showActive' } : undefined
  // (Cmd+1 on a Mac, as in Excel there; Ctrl+1 everywhere)
  if (e.code === 'Digit1' && !shift && ctrl !== meta && (ctrl || isApple())) return { do: 'formatCells' }
  if (!ctrl || meta) return undefined
  // (not the digits of the number pad)
  if (/^Digit\d$/.test(e.code)) {
    const k = keyOf(e)
    if (k === '9') return { rows: shift ? 'unhideRows' : 'hideRows' }
    if (k === '0') return { rows: shift ? 'unhideCols' : 'hideCols' }
    return shift && Object.hasOwn(FORMATS, k) ? { numFmt: FORMATS[k] } : undefined
  }
  if (shift && e.key === '~') return { numFmt: 'General' }
  // (the key left of 1, whatever it types on the layout)
  if (!shift && (e.key === '`' || e.code === 'Backquote')) return { do: 'showFormulas' }
  if (whole !== 'row' && whole !== 'col') return undefined
  if (e.key === '-' && !shift) return { rows: whole === 'row' ? 'delRow' : 'delCol' }
  if (e.key === '+' || (e.code === 'Equal' && shift && e.key === '=')) return { rows: whole === 'row' ? 'rowAbove' : 'colLeft' }
  return undefined
}

/** OOXML worksheet limits. Imported CSV row counts and the generic view axes may exceed these. */
export const MAX_COL = 16_384
export const MAX_ROWS = 1_048_576
/** the characters (UTF-16 units) a cell holds: a workbook with more in one is one Excel repairs */
export const MAX_CELL_TEXT = 32_767
/** how an entry longer than that is refused, after the name of its cell (the view says it in its language) */
export const CELL_TOO_LONG = 'A cell holds at most 32,767 characters: nothing was entered'
/** the width (px) of a column of a sheet that does not give its own */
export const DEFAULT_COL_W = 64
/** past the rows of any text file: what bounds a row of a sheet longer than Excel's (see `SheetData.rowLimit`) */
export const MAX_TEXT_ROWS = 2 ** 31
export const MAX_ROW_HEIGHT_PT = 409.5
export const MAX_COL_WIDTH = 255

/** Conservative drawing geometry budget: a whole worksheet at its largest cell sizes, in CSS px. */
export const MAX_SHEET_WIDTH_PX = MAX_COL * (MAX_COL_WIDTH * 7 + 8)
export const MAX_SHEET_HEIGHT_PX = MAX_ROWS * MAX_ROW_HEIGHT_PT * (4 / 3)

export function ooxmlNumber(value: string | undefined, min: number, max: number): number | undefined {
  if (value === undefined || !value.trim()) return undefined
  const n = Number(value)
  return Number.isFinite(n) && n >= min && n <= max ? n : undefined
}

/**
 * A size of the file, at most `max`: a width or a height past what Excel allows is the largest it allows (other
 * programs write them, and show them). Undefined when it is no number, or under `min`.
 */
export function ooxmlCapped(value: string | undefined, min: number, max: number): number | undefined {
  if (value === undefined || !value.trim()) return undefined
  const n = Number(value)
  return Number.isFinite(n) && n >= min ? Math.min(max, n) : undefined
}

export function ooxmlInt(value: string | undefined, min: number, max: number): number | undefined {
  const n = ooxmlNumber(value, min, max)
  return Number.isSafeInteger(n) ? n : undefined
}

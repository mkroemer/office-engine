/**
 * The Name box: the place a text typed there names (`B7`, `A1:C9`, `'Sheet 2'!A:A`, a defined name, a table), and the
 * name of the cells selected.
 */
import { parseFormula, type Ast } from './formula'
import type { Range } from './types'
import { colIndex, MAX_COL, MAX_ROWS, type XlsxWorkbook } from './workbook'

/** a name that stands for cells written in full, `Sheet!$A$1:$B$9`: those of a formula (OFFSET) or read from another cell are not looked up */
const FIXED = /^(?:'((?:[^']|'')+)'|([^\s'!:,()"]+))!\$([A-Z]{1,3})\$(\d{1,7})(?::\$([A-Z]{1,3})\$(\d{1,7}))?$/i
const COLUMNS = /^(?:'((?:[^']|'')+)'|([^\s'!:,()"]+))!\$([A-Z]{1,3}):\$([A-Z]{1,3})$/i
const ROWS = /^(?:'((?:[^']|'')+)'|([^\s'!:,()"]+))!\$(\d{1,7}):\$(\d{1,7})$/
const keyOf = (g: Range) => `${g.r0}:${g.c0}:${g.r1}:${g.c1}`

/** the cells a name stands for, and their sheet in small letters */
function fixed(text: string): { sheet: string; at: Range } | undefined {
  const m = FIXED.exec(text) ?? COLUMNS.exec(text) ?? ROWS.exec(text)
  if (!m) return undefined
  const sheet = (m[1]?.replace(/''/g, "'") ?? m[2]).toLowerCase()
  const at =
    m.length === 7
      ? { r0: Number(m[4]) - 1, c0: colIndex(m[3]), r1: Number(m[6] ?? m[4]) - 1, c1: colIndex(m[5] ?? m[3]) }
      : /\d/.test(m[3])
        ? { r0: Number(m[3]) - 1, c0: 0, r1: Number(m[4]) - 1, c1: MAX_COL - 1 }
        : { r0: 0, c0: colIndex(m[3]), r1: MAX_ROWS - 1, c1: colIndex(m[4]) }
  return { sheet, at }
}

/** the names by the cells they stand for, of each sheet asked about: found once, until the names are read again */
const found = new WeakMap<object, Map<number, Map<string, string>>>()

/** the first name, by the alphabet, that stands for exactly these cells of a sheet, or the table whose data they are */
export function nameOf(wb: XlsxWorkbook, sheet: number, at: Range): string | undefined {
  const own = wb.sheets[sheet]?.name.toLowerCase()
  if (own === undefined) return undefined
  let sheets = found.get(wb.names)
  if (!sheets) found.set(wb.names, (sheets = new Map()))
  let by = sheets.get(sheet)
  if (!by) {
    sheets.set(sheet, (by = new Map()))
    for (const { name, of } of wb.bookNames(sheet, false)) {
      const x = fixed(of)
      if (x?.sheet === own && !by.has(keyOf(x.at))) by.set(keyOf(x.at), name)
    }
  }
  const t = wb.tables.find((t) => t.sheet.toLowerCase() === own && t.r0 + t.headers === at.r0 && t.r1 - t.totals === at.r1 && t.c0 === at.c0 && t.c1 === at.c1)
  return by.get(keyOf(at)) ?? t?.name
}

/**
 * The cells a text typed in the Name box names, read at the active cell; undefined: none. Of a list of addresses
 * (`A1:B2,D4`) and of a name for several areas, the first is the result and the others are `more`; areas on other
 * sheets than the first one's cannot be selected with it and are left out.
 */
export function placeOfText(wb: XlsxWorkbook, sheet: number, text: string, r: number, c: number): (Range & { sheet: number; more?: Range[] }) | undefined {
  const t = text.trim().replace(/^=/, '')
  if (!t) return undefined
  const all = (text: string, depth: number): ReturnType<typeof placeOfText> => {
    const parts = areasIn(text)
    if (parts.length < 2) return undefined
    const [head, ...others] = parts.map((p) => first(p, depth + 1))
    if (!head || others.includes(undefined)) return undefined
    const more = others.flatMap((o) => (o && o.sheet === head.sheet ? [{ r0: o.r0, c0: o.c0, r1: o.r1, c1: o.c1 }, ...(o.more ?? [])] : []))
    return { ...head, more: [...(head.more ?? []), ...more] }
  }
  const first = (t: string, depth: number): ReturnType<typeof placeOfText> => {
    let ast: Ast
    try {
      ast = parseFormula(t)
    } catch {
      return undefined
    }
    if (ast.type === 'name' && depth < 8) {
      const defs = wb.names.get(ast.name.toLowerCase())
      const def = defs?.find((n) => n.local === sheet) ?? defs?.find((n) => n.local === undefined)
      if (def && /,/.test(def.text)) return all(def.text, depth) ?? wb.calc.cellsOf(sheet, t, r, c)
    }
    return wb.calc.cellsOf(sheet, t, r, c)
  }
  return all(t, 0) ?? first(t, 0)
}

/** the parts of a list of areas, at the commas that are not in the name of a sheet or inside parentheses */
function areasIn(text: string): string[] {
  let ast: Ast
  try {
    ast = parseFormula(`(${text})`)
  } catch {
    return []
  }
  if (ast.type !== 'union') return []
  return text.match(/(?:'(?:[^']|'')*'|\([^()]*\)|[^',()])+/g) ?? []
}

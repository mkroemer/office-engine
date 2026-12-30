/**
 * The other workbooks formulas read (`[1]Sheet1!A1`), as far as this file knows them: the values it keeps of the last
 * time they were read (`xl/externalLinks/externalLinkN.xml`, ECMA-376 §18.14). Read, never written: the parts are
 * saved as they are.
 */
import type { OpcPackage, Rels } from '../opc'
import { kid, kids, type XEl } from '../xml'
import { colIndex } from './formula/refs'
import { ERR, ERROR_CODES, FormulaError, type ErrorCode, type Value } from './formula/types'
import { MAX_COL } from './limits'

export interface ExternalSheet {
  /** by cell (row * MAX_COL + column) */
  cells: Map<number, Value>
  /** the rows that have one, by column, in order */
  filled: Map<number, number[]>
  /** how far they reach */
  rows: number
  cols: number
}

function valueOf(c: XEl): Value {
  const v = kid(c, 'v')?.t
  if (v === undefined) return null
  switch (c.a.t) {
    case 'b':
      return v === '1' || v === 'true'
    case 'e':
      return ERROR_CODES.includes(v as ErrorCode) ? new FormulaError(v as ErrorCode) : ERR.VALUE
    case 'str':
    case 's':
      return v
    default:
      return Number.isFinite(Number(v)) ? Number(v) : v
  }
}

/** the sheets of the linked workbooks, by the name a formula gives them, lower case: `[1]sheet1` */
export async function readExternalLinks(pkg: OpcPackage, root: XEl | undefined, rels: Rels): Promise<Map<string, ExternalSheet>> {
  const out = new Map<string, ExternalSheet>()
  // (`[n]` counts the references in the order the workbook lists them)
  const refs = kids(kid(root, 'externalReferences'), 'externalReference')
  for (let n = 0; n < refs.length; n++) {
    const rel = rels.get(refs[n].a['r:id'])
    if (!rel || rel.external || !pkg.has(rel.target)) continue
    const book = kid(await pkg.xml(rel.target, false), 'externalBook')
    const names = kids(kid(book, 'sheetNames'), 'sheetName').map((s) => s.a.val ?? '')
    for (const data of kids(kid(book, 'sheetDataSet'), 'sheetData')) {
      const name = names[Number(data.a.sheetId)]
      if (name === undefined) continue
      const sheet: ExternalSheet = { cells: new Map(), filled: new Map(), rows: 0, cols: 0 }
      for (const row of kids(data, 'row')) {
        for (const c of kids(row, 'cell')) {
          const m = /^([A-Za-z]{1,3})(\d{1,7})$/.exec(c.a.r ?? '')
          if (!m) continue
          const r = Number(m[2]) - 1
          const col = colIndex(m[1])
          if (r < 0 || col >= MAX_COL) continue
          sheet.cells.set(r * MAX_COL + col, valueOf(c))
          const at = sheet.filled.get(col)
          if (at) at.push(r)
          else sheet.filled.set(col, [r])
          sheet.rows = Math.max(sheet.rows, r + 1)
          sheet.cols = Math.max(sheet.cols, col + 1)
        }
      }
      for (const at of sheet.filled.values()) at.sort((a, b) => a - b)
      out.set(`[${n + 1}]${name}`.toLowerCase(), sheet)
    }
  }
  return out
}

/** whether the file keeps a value of one of these cells at least: the others among them are taken for empty, as Excel does */
export function externalKnown(sheet: ExternalSheet | undefined, r0: number, c0: number, r1: number, c1: number): boolean {
  if (!sheet) return false
  if (r0 === r1 && c0 === c1) return sheet.cells.has(r0 * MAX_COL + c0)
  for (const [c, rows] of sheet.filled) {
    if (c < c0 || c > c1) continue
    let lo = 0
    for (let hi = rows.length; lo < hi; ) {
      const mid = (lo + hi) >> 1
      if (rows[mid] < r0) lo = mid + 1
      else hi = mid
    }
    if (rows[lo] <= r1) return true
  }
  return false
}

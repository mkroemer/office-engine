/**
 * The links of a cell: the one the file gives it (`<hyperlink>`, to an address outside the file or to a place in the
 * workbook), the HYPERLINK function its formula calls, or the web and mail addresses written in its text.
 */
import { findLinks } from '../url'
import { parseFormula, stripFunctionPrefixes, type Ast } from './formula'
import type { Rel } from '../opc'
import { linksAfter, placeRels, type RefChange } from './follow'
import type { CellLink, Merge } from './types'
import { MAX_COL } from './limits'
import { formulaAt } from './structure'
import { parseRange, type SheetData, type XlsxWorkbook } from './workbook'

/** a link of the file as it is now: its element's attributes, on the cells it is on */
type Placed = { link: SheetData['links'][number]; range: Merge | null }

/** where the links of the file are now, by sheet: worked out again when cells moved since (`followRev`) */
const placed = new WeakMap<SheetData, { key: string; at: Placed[]; log: RefChange[]; count: number; links: SheetData['links'] }>()

/** the links of the sheet `d` as read, with the relationships of its part: one that names a place by one says it itself */
export function readPlaces(d: SheetData, rels: Map<string, Rel> | undefined) {
  const places = placeRels(rels)
  if (!places.size || !d.links.some((l) => l.rid !== undefined && places.has(l.rid))) return
  d.links = d.links.map((l) => {
    const place = l.rid === undefined ? undefined : places.get(l.rid)
    return place === undefined ? l : { ...l, rid: undefined, location: l.location ?? place }
  })
  placed.delete(d)
}

/** the links of the file, on the cells each is on now (null: they were deleted), naming the places as they are now */
function linksNow(wb: XlsxWorkbook, sheet: number, d: SheetData): Placed[] {
  const key = `${wb.followRev}\n${wb.sheets[sheet].name}\n${d.links.length}`
  const had = placed.get(d)
  if (had && had.key === key) return had.at
  const info = wb.sheets[sheet]
  const log = wb.followLog.slice(wb.followSince.get(info.path) ?? 0)
  // (from where the changes made before left them, while those are still made: not all over again for each)
  const on = had && had.count === d.links.length && had.log.every((c, i) => log[i] === c) ? had : undefined
  const links = linksAfter(on ? on.links : d.links, on ? log.slice(on.log.length) : log, info.path, info.name)
  const at = links.map((link) => {
    // (a link is on one range: the first, of a list a file wrote)
    const rg = parseRange(link.ref.trim().split(/\s+/)[0])
    return { link, range: rg && rg.r0 >= 0 && rg.c0 >= 0 && rg.r1 >= rg.r0 && rg.c1 >= rg.c0 ? rg : null }
  })
  placed.set(d, { key, at, log, count: d.links.length, links })
  return at
}

/** a place of the workbook as written in a link (`'Sheet 2'!B3`, `A1`, a defined name): its sheet and first cell */
function placeOf(wb: XlsxWorkbook, text: string, sheet: number, depth = 0): CellLink['goto'] {
  let ast: Ast
  try {
    ast = parseFormula(text.replace(/^#/, ''))
  } catch {
    return undefined
  }
  if (ast.type === 'name' && depth === 0) {
    // a defined name: the one local to the sheet first, else the workbook's
    const defs = wb.names.get(ast.name.toLowerCase()) ?? []
    const def = defs.find((n) => n.local === sheet) ?? defs.find((n) => n.local === undefined)
    return def ? placeOf(wb, def.text, sheet, 1) : undefined
  }
  if (ast.type !== 'ref') return undefined
  const { ref } = ast
  const at = ref.sheet === undefined ? sheet : wb.sheets.findIndex((s) => s.name.toLowerCase() === ref.sheet!.toLowerCase())
  return at < 0 ? undefined : { sheet: at, r: ref.r0, c: ref.c0 }
}

/** the link the file gives cell (r, c) of a sheet, if any */
async function fileLink(wb: XlsxWorkbook, sheet: number, d: SheetData, r: number, c: number): Promise<CellLink | undefined> {
  const links = linksNow(wb, sheet, d)
  // (the last one of the file wins, as in Excel, where two are on a cell)
  let i = links.length - 1
  for (; i >= 0; i--) {
    const g = links[i].range
    if (g && r >= g.r0 && r <= g.r1 && c >= g.c0 && c <= g.c1) break
  }
  return i < 0 ? undefined : resolve(wb, sheet, links[i].link)
}

/** where a `<hyperlink>` of a sheet leads; none: undefined */
async function resolve(wb: XlsxWorkbook, sheet: number, l: SheetData['links'][number]): Promise<CellLink | undefined> {
  const info = wb.sheets[sheet]
  const out: CellLink = { from: 'file' }
  if (l.rid) {
    const rel = (await wb.pkg.rels(info.path).catch(() => undefined))?.get(l.rid)
    // (an address outside the file: a part of the package is none to open)
    if (rel?.external && rel.target) out.href = l.location ? `${rel.target}#${l.location}` : rel.target
  }
  if (!out.href && l.location) {
    out.location = l.location
    out.goto = placeOf(wb, out.location, sheet)
  }
  if (l.tooltip) out.tooltip = l.tooltip
  return out.href || out.location ? out : undefined
}

/** the links the file gives a sheet's cells with the cells each is on now, in the file's order */
export async function fileLinks(wb: XlsxWorkbook, sheet: number, d: SheetData): Promise<{ range: Merge; link: CellLink }[]> {
  const out: { range: Merge; link: CellLink }[] = []
  // (a move of another sheet may have brought links to one that had none)
  for (const { link: l, range } of linksNow(wb, sheet, d)) {
    const link = range && (await resolve(wb, sheet, l))
    if (range && link) out.push({ range: { ...range }, link })
  }
  return out
}

const NO_LINK: Ast = { type: 'str', value: '' }
const call = (name: string, args: Ast[]): Ast => ({ type: 'call', name, args })

/**
 * What a formula gives as the address of its link, as a formula: the first argument of the HYPERLINK its value comes
 * from, through the functions that choose one of their arguments. Undefined: its value is not that of a HYPERLINK.
 */
function addressOf(a: Ast): Ast | undefined {
  if (a.type !== 'call') return undefined
  const { args } = a
  const name = a.name.toUpperCase().replace(/^_XLFN\.(?:_XLWS\.)?/, '')
  /** the call with the addresses of the arguments it chooses from (`chosen`) in their place */
  const choose = (chosen: (i: number) => boolean) => {
    const to = args.map((x, i) => (chosen(i) ? addressOf(x) : undefined))
    return to.some(Boolean) ? call(a.name, args.map((x, i) => (chosen(i) ? (to[i] ?? NO_LINK) : x))) : undefined
  }
  switch (name) {
    case 'HYPERLINK':
      return args[0]
    case 'IF':
    case 'CHOOSE':
      return choose((i) => i > 0)
    case 'IFS':
      return choose((i) => i % 2 === 1)
    case 'SWITCH':
      return choose((i) => i > 0 && (i % 2 === 0 || i === args.length - 1))
    case 'LET':
      return choose((i) => i === args.length - 1)
    case 'IFERROR':
    case 'IFNA': {
      const [first, other] = [args[0] && addressOf(args[0]), args[1] && addressOf(args[1])]
      return first || other ? call('IF', [call(name === 'IFNA' ? 'ISNA' : 'ISERROR', [args[0]]), other ?? NO_LINK, first ?? NO_LINK]) : undefined
    }
  }
  return undefined
}

/** how often the rows an address is computed from are brought into memory for it (a sheet read by pages) */
const FETCHES = 4

/**
 * The link the formula of cell (r, c) makes calling HYPERLINK: `=HYPERLINK("https://…", "name")`, `=HYPERLINK("#Sheet2!A1")`,
 * its address also computed (`"https://…/"&B1`), in a branch of an IF. It is computed when asked for: nothing of it is
 * kept, so it is the one of the values the cells hold now. A sheet it reads that is not there yet is waited for
 * (`wait`), or read while the cell shows no link: the sheet is said to have changed then.
 */
async function formulaLink(wb: XlsxWorkbook, sheet: number, d: SheetData, r: number, c: number, formula: string, wait: boolean): Promise<CellLink | undefined> {
  if (!/HYPERLINK\s*\(/i.test(formula)) return undefined
  const key = r * MAX_COL + c
  let ast: Ast | undefined
  try {
    ast = addressOf(parseFormula(formula.replace(/^=/, '')))
  } catch {
    return undefined
  }
  if (!ast) return undefined
  let value: unknown = ast.type === 'str' ? ast.value : undefined
  if (ast.type !== 'str') {
    const need = wb.calc.sheetsRead(sheet, key, ast).filter((i) => {
      const x = wb.sheetsData.get(i)
      return !x?.done && !x?.error
    })
    if (need.length) {
      // (the sheet of the cell itself being read: it is asked again once it is)
      if (!wait) return void (need.includes(sheet) || wb.restyleLater(d, need, 'recalc'))
      await Promise.all(need.map((i) => wb.loadSheet(i, () => {}).catch(() => {})))
      await wb.settled()
    }
    for (let i = 0; i < FETCHES; i++) {
      const got = wb.calc.partOf(sheet, key, ast)
      value = got.value
      const of = got.rows && wb.sheetsData.get(got.rows.sheet)
      if (!of) break
      try {
        await wb.ensure(of, got.rows!.r0, Math.min(got.rows!.r1, of.maxRow))
      } catch {
        // (more than fits: no link)
        break
      }
    }
  }
  const target = typeof value === 'string' ? value.trim() : ''
  if (!target) return undefined
  if (target.startsWith('#')) {
    const location = target.slice(1)
    return { from: 'formula', location, goto: placeOf(wb, location, sheet) }
  }
  return { from: 'formula', href: target }
}

/**
 * The links of cell (r, c): the file's, else its formula's HYPERLINK, else the addresses its text holds (`text`: its
 * value, when it is a text). None: an empty list. `wait`: see `formulaLink`.
 */
export async function linksAt(wb: XlsxWorkbook, sheet: number, d: SheetData, r: number, c: number, formula: string | undefined, text: string | undefined, wait = false): Promise<CellLink[]> {
  const own = await fileLink(wb, sheet, d, r, c)
  if (own) return [own]
  const f = formula ? await formulaLink(wb, sheet, d, r, c, formula, wait) : undefined
  if (f) return [f]
  return text ? findLinks(text, 5).map((l) => ({ from: 'text' as const, href: l.href })) : []
}

/**
 * The addresses outside the workbook the cells of rows [r0, r1) lead to, as [row, column, address]: the links of the
 * file and those of HYPERLINK formulas. The addresses in a cell's text are not told of: its reader finds them there.
 */
export async function hrefsIn(wb: XlsxWorkbook, sheet: number, d: SheetData, r0: number, r1: number): Promise<[number, number, string][]> {
  await wb.ensure(d, r0, r1 - 1)
  const end = Math.min(r1, d.rows.length)
  const at = new Map<number, string | undefined>()
  // (the last one of the file wins, as in `fileLink`; one to a place in the workbook leads to no address)
  for (const { range, link } of await fileLinks(wb, sheet, d))
    for (let r = Math.max(r0, range.r0); r <= Math.min(range.r1, end - 1); r++) {
      const row = d.rows[r]
      for (let k = 0; row && k < row.length; k += 4) {
        const c = row[k] as number
        if (c >= range.c0 && c <= range.c1) at.set(r * MAX_COL + c, link.href)
      }
    }
  for (let r = r0; r < end; r++) {
    const row = d.rows[r]
    for (let k = 0; row && k < row.length; k += 4) {
      const key = r * MAX_COL + (row[k] as number)
      if (at.has(key)) continue
      // (a shared formula is asked for the word as it is written once, before it is written out for this cell: few have it)
      const written = d.formulas.get(key) ?? (d.sharedExpanded ? undefined : d.shared.get(d.depOf.get(key) ?? -1)?.text)
      const formula = written && /HYPERLINK\s*\(/i.test(written) ? formulaAt(d, key) : undefined
      if (formula) at.set(key, (await formulaLink(wb, sheet, d, r, row[k] as number, stripFunctionPrefixes(formula), true))?.href)
    }
  }
  return [...at].flatMap(([key, href]) => (href ? [[Math.floor(key / MAX_COL), key % MAX_COL, href] as [number, number, string]] : []))
}

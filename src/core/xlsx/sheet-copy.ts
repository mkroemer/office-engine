/**
 * What a copy of a sheet has of the original's relationships, and how what it copies names itself. One rule for each
 * relationship: the part is copied and related to the copy, or shared where one part may serve two sheets, or what
 * refers to it goes and the user is told (`NotCopied`). No `r:id` of the copy is left without its relationship, which
 * Excel reports as damage. Comments are the editor's: they are copied as comments (`copyComments`).
 *
 * The parts made are a function of what is in the package and of the names of the two sheets: every copy of a room
 * makes the same.
 */
import { dirOf, relativeTarget, relsPathFor, resolvePath, type OpcPackage } from '../opc'
import { escText, getAttr, isNode, kidsOf, local, parseRaw, rootEl, serialize, setAttr, type RChild, type RNode } from '../raw'
import { decodeEntities } from '../xml'
import { relIdsIn, relPrefixes } from '../pptx/prune'
import { usedBlocks } from './comments'
import { followNodes, rewriteDrawn, rewriteFor, rewriteTable } from './follow'
import { renameSheetInFormula, tableRenamer } from './formula'
import { MAX_COL, MAX_ROWS } from './limits'
import type { NotCopied } from './types'

/** a part of one sheet's own, which names nothing the workbook has to know: the copy gets the same again */
const COPIED = new Set(['printerSettings', 'customProperty'])
/** a part any number of sheets may name: the picture behind the cells */
const SHARED = new Set(['image'])
/** what the copy does not get, by the type of the relationship: what the user is told it lacks */
const LEFT: Record<string, NotCopied> = { ctrlProp: 'controls', control: 'controls', oleObject: 'objects', package: 'objects', slicer: 'slicers', timeline: 'timelines', queryTable: 'queries' }
/** of what a drawing or a table leads to, what the two sheets have together; anything else is copied with it */
const TOGETHER = /\/(?:image|hyperlink|video|audio|media|worksheet|chartsheet|slide|pivotCacheDefinition)$/
/** an anchor that only holds the place of what is not copied: a form control, an embedded object, a slicer, a timeline */
const PLACEHOLDER = /compatExt\b|<(?:[\w.-]+:)?(?:slicer|timeslicer)\b/

/** what stays of an element without the relationship it names: itself, where the id is not required of it */
const optional = (n: RNode) => local(n.q) === 'pageSetup' || (local(n.q) === 'hyperlink' && getAttr(n, 'location') !== undefined)

const ROWS = /<(?:[\w.-]+:)?sheetData\b[^>]*?(?:\/>|>[\s\S]*<\/(?:[\w.-]+:)?sheetData>)/
const HELD = '<!--rows-->'

/** whether `n` holds an element: the empty fallback of an mc:AlternateContent is none */
const holds = (n: RNode): boolean => n.c.some((c) => isNode(c) && (local(c.q) !== 'Fallback' || c.c.some(isNode)))

/** takes what names a relationship that is not `kept` out of `n`, and what holds nothing without it */
function unlink(n: RNode, prefixes: Set<string>, kept: (id: string) => boolean) {
  n.c = n.c.filter((c) => {
    if (!isNode(c)) return true
    for (const m of c.a.matchAll(/([\w.-]+):([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
      if (!prefixes.has(m[1]) || kept(m[3] ?? m[4] ?? '')) continue
      if (!optional(c)) return false
      setAttr(c, `${m[1]}:${m[2]}`, undefined)
    }
    const had = holds(c)
    unlink(c, prefixes, kept)
    if (local(c.q) === 'tableParts' && getAttr(c, 'count') !== undefined) setAttr(c, 'count', String(kidsOf(c, 'tablePart').length))
    // (a list of nothing but what went, or the branch of an mc:AlternateContent that wrapped it)
    return !had || holds(c)
  })
}

/** what the copy is of, what it is called, and what the editor knows of it */
export interface SheetCopy {
  from: { path: string; name: string }
  to: { path: string; name: string }
  /** the paths of all the sheets: table ids and names are the workbook's */
  sheets: string[]
  /** the defined names by their names in lower case, with their formulas */
  names: Map<string, string>
  /** a drawing of the sheet as it is written for the sizes it has now */
  drawing: (xml: string) => string
}

/** a name a cell or a row and column has: not one for a table */
const isRef = (name: string) => {
  const m = /^([A-Za-z]{1,3})(\d+)$/.exec(name)
  if (m) return [...m[1].toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) <= MAX_COL && Number(m[2]) <= MAX_ROWS
  return /^(?:R\d*C?\d*|C\d*)$/i.test(name)
}

/**
 * The names and ids the copies of the tables of the sheet take, as Excel gives them (`Table1` → `Table12`), and the
 * parts they are read from.
 */
async function namedTables(pkg: OpcPackage, copy: SheetCopy) {
  const taken = new Set(copy.names.keys())
  let id = 0
  const own: { rel: string; part: string; name: string; to: string; id: number }[] = []
  const tables: { rel: string; part: string; name: string }[] = []
  for (const sheet of copy.sheets) {
    for (const rel of (await pkg.rels(sheet).catch(() => undefined))?.values() ?? []) {
      if (!rel.type.endsWith('/table') || rel.external || !pkg.has(rel.target)) continue
      const t = await pkg.xml(rel.target, false).catch(() => undefined)
      if (!t) continue
      for (const n of [t.a.name, t.a.displayName]) if (n) taken.add(n.toLowerCase())
      id = Math.max(id, Number(t.a.id) || 0)
      const name = t.a.displayName ?? t.a.name
      if (sheet === copy.from.path && name) tables.push({ rel: rel.id, part: rel.target, name })
    }
  }
  for (const t of tables) {
    let to = ''
    for (let n = 2; !to || taken.has(to.toLowerCase()); n++) {
      to = `${t.name.slice(0, 250)}${n}`
      if (isRef(to)) to = `${t.name.slice(0, 250)}_${n}`
    }
    taken.add(to.toLowerCase())
    own.push({ ...t, to, id: ++id })
  }
  return own
}

/** the table part `xml` as the copy has it: its own name and id, no uid, and bound to no query or XML map */
function tableCopy(xml: string, name: string, id: number, bound: () => void): string {
  const nodes = parseRaw(xml)
  const table = rootEl(nodes)!
  const strip = (n: RNode, names: RegExp) => void (n.a = n.a.replace(names, ''))
  setAttr(table, 'id', String(id))
  setAttr(table, 'name', name)
  setAttr(table, 'displayName', name)
  if ((getAttr(table, 'tableType') ?? 'worksheet') !== 'worksheet') bound()
  strip(table, /\s(?:[\w.-]+:uid|tableType|connectionId)\s*=\s*("[^"]*"|'[^']*')/g)
  const walk = (n: RNode) => {
    strip(n, /\s(?:[\w.-]+:uid|queryTableFieldId|uniqueName)\s*=\s*("[^"]*"|'[^']*')/g)
    n.c = n.c.filter((c) => !(isNode(c) && local(c.q) === 'xmlColumnPr'))
    for (const c of n.c) if (isNode(c)) walk(c)
  }
  for (const c of table.c) if (isNode(c)) walk(c)
  return serialize(nodes)
}

/** the first block of shape numbers of copied header pictures: above those the drawings of notes take (`blockOf`) */
const HEADER_BLOCKS = 8192

/** the drawing `vml` with blocks of shape numbers no drawing of the package has */
async function renumbered(pkg: OpcPackage, vml: string): Promise<string> {
  const { blocks } = await usedBlocks(pkg)
  const own = new Map<number, number>()
  let free = HEADER_BLOCKS
  const to = (block: number) => {
    let b = own.get(block)
    if (b === undefined) {
      while (blocks.has(free)) free++
      own.set(block, (b = free++))
    }
    return b
  }
  return vml
    .replace(/(<o:idmap\b[^>]*?\sdata\s*=\s*)(["'])([^"']*)\2/, (_, head: string, q: string, data: string) => `${head}${q}${data.split(',').map((n) => to(Number(n))).join(',')}${q}`)
    .replace(/_x0000_s(\d+)/g, (_, n: string) => `_x0000_s${to(Math.floor(Number(n) / 1024)) * 1024 + (Number(n) % 1024)}`)
}

/** the drawing `xml` without the anchors that hold the place of what is not copied; empty when it has none left */
function ownAnchors(xml: string): { xml: string; any: boolean } {
  const nodes = parseRaw(xml)
  const root = rootEl(nodes)
  if (!root) return { xml, any: false }
  const before = root.c.length
  root.c = root.c.filter((c) => !(isNode(c) && PLACEHOLDER.test(serialize([c]))))
  return { xml: root.c.length === before ? xml : serialize(nodes), any: root.c.some(isNode) }
}

/** what a part and what it leads to are, to be rewritten by their kind */
async function partsUnder(pkg: OpcPackage, part: string, type: string, out: { path: string; type: string }[] = []) {
  if (out.some((p) => p.path === part)) return out
  out.push({ path: part, type })
  for (const r of (await pkg.rels(part).catch(() => undefined))?.values() ?? []) if (!r.external && !TOGETHER.test(r.type) && pkg.has(r.target)) await partsUnder(pkg, r.target, r.type.split('/').pop()!, out)
  return out
}

/**
 * Relates the copy of a sheet to what it has of the original's, and returns `xml`, the copy's, without what refers to
 * the rest, with what names the original or its tables naming the copy and its own. `formula`: how a formula of the
 * copy reads (also of the names local to it); `lacks`: what was not copied.
 */
export async function copySheet(pkg: OpcPackage, copy: SheetCopy, xml: string): Promise<{ xml: string; formula: (text: string) => string; lacks: NotCopied[] }> {
  const { from, to } = copy
  const lacks = new Set<NotCopied>()
  const tables = await namedTables(pkg, copy)
  const renameTables = tableRenamer(new Map([...tables].reverse().map((t) => [t.name.toLowerCase(), t.to])))
  const formula = (f: string) => renameTables(renameSheetInFormula(f, from.name, to.name))

  const prefixes = relPrefixes(xml)
  const rows = ROWS.exec(xml)?.[0]
  const nodes: RChild[] = parseRaw(rows ? xml.replace(rows, () => HELD) : xml)
  const root = rootEl(nodes)
  if (!root) return { xml, formula, lacks: [] }
  const path = relsPathFor(from.path)
  const rels = pkg.has(path) ? parseRaw(await pkg.text(path)) : undefined
  const list = rels ? kidsOf(rootEl(rels), 'Relationship') : []
  const targetOf = (r: RNode) => resolvePath(dirOf(from.path), getAttr(r, 'Target') ?? '')
  const external = (r: RNode) => getAttr(r, 'TargetMode') === 'External'
  const type = (r: RNode) => (getAttr(r, 'Type') ?? '').split('/').pop()!
  // the older drawing of a header or footer (its pictures); the other one is of notes, form controls and objects
  const headed = new Set(kidsOf(root, 'legacyDrawingHF').map((n) => getAttr(n, 'id', true)))
  const makes: Record<string, (r: RNode, target: string) => Promise<string | undefined>> = {
    drawing: async (_r, target) => {
      const own = ownAnchors(copy.drawing(await pkg.text(target)))
      if (!own.any) return undefined
      const made = await pkg.clonePart(target, (t) => !TOGETHER.test(t))
      pkg.setPart(made, own.xml)
      await rewriteDrawn(pkg, await partsUnder(pkg, made, 'drawing'), formula, copy.names, { from: from.name, to: to.name })
      return made
    },
    table: async (r, target) => {
      const t = tables.find((x) => x.rel === getAttr(r, 'Id'))
      if (!t) return undefined
      // (not what the table of a query leads to: the copy holds the values, bound to nothing)
      const made = await pkg.clonePart(target, () => false)
      pkg.setPart(relsPathFor(made), null)
      pkg.setPart(made, rewriteTable(tableCopy(await pkg.text(target), t.to, t.id, () => lacks.add('queries')), formula))
      return made
    },
    pivotTable: async (_r, target) => {
      const made = await pkg.clonePart(target, (t) => !TOGETHER.test(t))
      const own = await pkg.text(made)
      const bare = own.replace(/(<(?:[\w.-]+:)?pivotTableDefinition\b[^>]*?)\s+[\w.-]+:uid\s*=\s*("[^"]*"|'[^']*')/, '$1')
      if (bare !== own) pkg.setPart(made, bare)
      return made
    },
    vmlDrawing: async (r, target) => {
      if (!headed.has(getAttr(r, 'Id'))) return undefined
      // (not under the name `vmlDrawing…`: a save makes those for notes, which the copies of a room have at other times)
      const made = pkg.freeName('xl/drawings', 'vmlDrawingHF', 'vml')
      pkg.setPart(made, await renumbered(pkg, await pkg.text(target)))
      if (pkg.has(relsPathFor(target))) pkg.setPart(relsPathFor(made), await pkg.text(relsPathFor(target)))
      return made
    },
  }
  const made = new Map<string, string>()
  const usable = new Set<string>()
  for (const r of list) {
    const id = getAttr(r, 'Id')!
    const kind = type(r)
    if (LEFT[kind]) lacks.add(LEFT[kind])
    else if (kind === 'vmlDrawing' && !external(r) && !headed.has(id) && pkg.has(targetOf(r))) {
      // (a shape of the older drawing that is no note is a control or an object)
      if (/ObjectType\s*=\s*["'](?!Note["'])/.test(await pkg.text(targetOf(r)))) lacks.add('controls')
    }
    if (external(r)) usable.add(id)
    else if (pkg.has(targetOf(r))) {
      if (SHARED.has(kind)) usable.add(id)
      else if (COPIED.has(kind)) made.set(id, await pkg.clonePart(targetOf(r), () => false))
      else if (makes[kind]) {
        const part = await makes[kind](r, targetOf(r))
        if (part) made.set(id, part)
      }
      if (made.has(id)) usable.add(id)
    }
  }
  unlink(root, prefixes, (id) => usable.has(id))
  // what the sheet says in formulas, outside its rows: conditional formats, validations, sparklines…
  const rw = rewriteFor({ kind: 'rename', from: from.name, to: to.name })
  rw.formula = formula
  // (a link to a place stays where it pointed, as in Excel)
  rw.location = (text) => text
  root.c = followNodes(root.c, rw, from.name)
  const named = relIdsIn(root, prefixes)
  // (a pivot table is not named by the sheet's XML: its relationship is all there is)
  const own = list.filter((r) => named.has(getAttr(r, 'Id')!) || (type(r) === 'pivotTable' && made.has(getAttr(r, 'Id')!)))
  if (own.length) {
    for (const r of own) {
      const part = made.get(getAttr(r, 'Id')!)
      if (!external(r)) setAttr(r, 'Target', relativeTarget(dirOf(to.path), part ?? targetOf(r)))
    }
    const holder = rootEl(rels!)!
    holder.c = own
    pkg.setPart(relsPathFor(to.path), serialize(rels!))
  }
  const out = serialize(nodes)
  return { xml: rows ? out.replace(HELD, () => formulasIn(rows, formula)) : out, formula, lacks: [...lacks].sort() }
}

/** the rows of a sheet with the formulas of their cells passed through `formula` */
const formulasIn = (rows: string, formula: (text: string) => string) =>
  rows.replace(/(<(?:[\w.-]+:)?f\b[^>]*(?<!\/)>)([^<]+)(<\/(?:[\w.-]+:)?f>)/g, (all, open: string, f: string, close: string) => {
    const text = f.includes('&') ? decodeEntities(f) : f
    const next = formula(text)
    return next === text ? all : open + escText(next) + close
  })


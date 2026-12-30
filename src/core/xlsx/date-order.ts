/**
 * How a workbook reads the dates its formulas leave open (`"05/12/2026"`: `dateOrderOpen`): month first, or, where the
 * first of them was typed by somebody who writes the day first, day first. The file says the second in a custom document
 * property, which Excel shows (File > Info > Properties > Advanced) and keeps when it saves; Excel itself reads such dates
 * by the settings of the machine. A file without it is read month first, and none is written for that.
 */
import { relOfType, type OpcPackage } from '../opc'
import { XML_HEAD } from '../ooxml'
import { el, getAttr, isNode, kidsOf, local, parseRaw, prefixOf, rootEl, serialize, textContent, type RChild } from '../raw'
import { kids } from '../xml'

const NAME = 'FormulaDateOrder'
/** (Excel tells the names of properties apart without their case) */
const isOurs = (name: string | undefined) => name?.toLowerCase() === NAME.toLowerCase()
const DAY_FIRST = 'dmy'
const NS = 'http://schemas.openxmlformats.org/officeDocument/2006'
/** the set of properties a file's own ones are of */
const FMTID = '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}'

/** the formulas of the conditional formats in what follows the rows of a sheet, those of the 2010 extension too */
export function ruleFormulas(nodes: RChild[]): string[] {
  const out: string[] = []
  const walk = (n: RChild, within: boolean) => {
    if (!isNode(n)) return
    const name = local(n.q)
    if (within && (name === 'formula' || name === 'f')) out.push(textContent(n))
    else if (within && name === 'cfvo') out.push(getAttr(n, 'val') ?? '')
    if (within || /^(?:conditionalFormattings?|extLst|ext)$/.test(name)) for (const c of n.c) walk(c, within || name === 'conditionalFormatting')
  }
  for (const n of nodes) walk(n, false)
  return out
}

async function partOf(pkg: OpcPackage): Promise<string | undefined> {
  const rels = await pkg.rels('')
  const rel = relOfType(rels, 'custom-properties') ?? relOfType(rels, 'customProperties')
  return rel && pkg.has(rel.target) ? rel.target : undefined
}

export async function readDateOrder(pkg: OpcPackage): Promise<boolean> {
  const path = await partOf(pkg)
  const own = path && kids(await pkg.xml(path), 'property').find((p) => isOurs(p.a.name))
  return !!own && own.c.some((v) => v.t.trim().toLowerCase() === DAY_FIRST)
}

/** has the file saved from `pkg` say `dayFirst`: nothing is written where it says so already */
export async function writeDateOrder(pkg: OpcPackage, dayFirst: boolean): Promise<void> {
  if ((await readDateOrder(pkg).catch(() => false)) === dayFirst) return
  const had = await partOf(pkg)
  const path = had ?? 'docProps/custom.xml'
  const nodes = parseRaw(had ? await pkg.text(had) : `${XML_HEAD}<Properties xmlns="${NS}/custom-properties" xmlns:vt="${NS}/docPropsVTypes"></Properties>`)
  const root = rootEl(nodes)
  if (!root) return
  root.c = root.c.filter((n) => typeof n === 'string' || !isOurs(getAttr(n, 'name')))
  if (dayFirst) {
    const used = new Set(kidsOf(root, 'property').map((p) => Number(getAttr(p, 'pid'))))
    let pid = 2
    while (used.has(pid)) pid++
    // (the types in the namespace the file has them in: a strict one has its own)
    const types = /"([^"]*docPropsVTypes)"/.exec(root.a)?.[1] ?? `${NS}/docPropsVTypes`
    root.c.push(el(`${prefixOf(root.q)}property`, { fmtid: FMTID, pid: String(pid), name: NAME }, [el('vt:lpwstr', { 'xmlns:vt': types }, [DAY_FIRST])]))
    root.self = false
  }
  pkg.setPart(path, serialize(nodes))
  if (had) return
  await pkg.addRel('', `${NS}/relationships/custom-properties`, path)
  await pkg.setContentType(path, 'application/vnd.openxmlformats-officedocument.custom-properties+xml')
}

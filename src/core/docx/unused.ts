/**
 * What a save leaves out of a Word document once it was deleted: footnotes and endnotes no reference names, the
 * relationships a part no longer names (of a picture, a link, a chart…), the parts nothing leads to then, the lists made
 * here that no paragraph is in, and, where the pages changed, the package's thumbnail.
 *
 * Nothing is noted while editing: a save compares the copy of the package it writes with the file as it was opened, so
 * what undo (or a collaborator) brought back is kept, and what the file itself left unused stays. (A room's copies all
 * open the same upload, so they all drop the same.)
 */
import { OpcPackage, relsPathFor, type Rel } from '../opc'
import { drawingsOf, dropThumbnail, namedIn } from '../pptx/prune'
import { isNode, kidOf, kidsOf, local, getAttr, parseRaw, rootEl, serialize, type RChild, type RNode } from '../raw'

/** what a document has beside its text, and is never dropped whatever names it */
const ALWAYS_KEPT = /\/(settings|styles|numbering|fontTable|theme)$/

const noteIds = (xml: string, kind: string) =>
  new Set([...xml.matchAll(new RegExp(`<(?:[\\w.-]+:)?${kind}Reference(?=[\\s/>])[^>]*?\\s(?:[\\w.-]+:)?id\\s*=\\s*["'](-?\\d+)["']`, 'g'))].map((m) => m[1]))

/** takes out of the notes part the notes that the file's body referred to and the body to be saved does not */
async function dropNotes(pkg: OpcPackage, file: OpcPackage, mainPath: string) {
  const was = await file.text(mainPath)
  const now = await pkg.text(mainPath)
  for (const kind of ['footnote', 'endnote']) {
    const left = noteIds(now, kind)
    const gone = new Set([...noteIds(was, kind)].filter((id) => !left.has(id)))
    if (!gone.size) continue
    for (const r of (await pkg.rels(mainPath)).values()) {
      if (r.external || !r.type.endsWith(`/${kind}s`) || !pkg.has(r.target)) continue
      const nodes = parseRaw(await pkg.text(r.target))
      const root = rootEl(nodes)!
      const n = root.c.length
      // (a separator has a type of its own, and no reference)
      root.c = root.c.filter((c) => !(isNode(c) && local(c.q) === kind && gone.has(getAttr(c, 'id', true) ?? '') && (getAttr(c, 'type', true) ?? 'normal') === 'normal'))
      if (root.c.length !== n) pkg.setPart(r.target, serialize(nodes))
    }
  }
}

/** the lists the paragraphs (and styles) of an XML part are in, each with its level: `numId:ilvl` */
function listsIn(xml: string, out: Set<string>) {
  for (const [, inner] of xml.matchAll(/<(?:[\w.-]+:)?numPr(?:\s[^>]*)?>([\s\S]*?)<\/(?:[\w.-]+:)?numPr\s*>/g)) {
    const val = (tag: string) => new RegExp(`<(?:[\\w.-]+:)?${tag}\\s[^>]*?val\\s*=\\s*["']([^"']*)["']`).exec(inner)?.[1]
    const num = val('numId')
    if (num !== undefined) out.add(`${num}:${Number(val('ilvl') ?? 0)}`)
  }
}

/** `path` is what the file has, written anew: the file's own bytes then */
async function asItWas(pkg: OpcPackage, file: OpcPackage, path: string) {
  if (pkg.changed(path) !== undefined && file.has(path) && (await pkg.text(path)) === serialize(parseRaw(await file.text(path)))) pkg.restore(path)
}

/**
 * Takes out the lists that were made for paragraphs which are in none any more (switched off, undone, deleted), and the
 * levels a list of the file was given for them. A copy of the document that got the result alone (it joined from a
 * snapshot, or never had the paragraph as an item) has not made them, and is the same document.
 */
async function dropLists(pkg: OpcPackage, file: OpcPackage, mainPath: string) {
  const rel = [...(await pkg.rels(mainPath)).values()].find((r) => !r.external && r.type.endsWith('/numbering'))
  if (!rel || pkg.changed(rel.target) === undefined || !pkg.has(rel.target)) return
  const used = new Set<string>()
  for (const p of pkg.paths()) if (/\.xml$/i.test(p) && p !== rel.target && pkg.changed(p) !== undefined) listsIn(await pkg.text(p), used)
  const linked = [...(await file.rels(mainPath)).values()].some((r) => r.id === rel.id)
  const nodes = parseRaw(await pkg.text(rel.target))
  const root = rootEl(nodes)
  const was = file.has(rel.target) ? rootEl(parseRaw(await file.text(rel.target))) : undefined
  if (!root) return
  const id = (n: RNode | undefined, name = 'val') => (n && getAttr(n, name, true)) ?? ''
  const abstractOf = (n: RNode) => id(kidOf(n, 'abstractNumId'))
  const own = new Set(kidsOf(was, 'num').map((n) => id(n, 'numId')))
  const lists = new Set([...used].map((u) => u.slice(0, u.lastIndexOf(':'))))
  const gone = (c: RChild) => isNode(c) && local(c.q) === 'num' && !own.has(id(c, 'numId')) && !lists.has(id(c, 'numId'))
  root.c = root.c.filter((c) => !gone(c))
  const nums = kidsOf(root, 'num')
  const had = new Map(kidsOf(was, 'abstractNum').map((a) => [id(a, 'abstractNumId'), a]))
  // (a list that follows a list style has its levels in the abstract list that defines the style)
  const abstracts = new Map(kidsOf(root, 'abstractNum').map((a) => [id(a, 'abstractNumId'), a]))
  const levelsAt = (num: string) => {
    const at = nums.find((n) => id(n, 'numId') === num)
    const a = at && abstracts.get(abstractOf(at))
    const link = a && !kidsOf(a, 'lvl').length ? id(kidOf(a, 'numStyleLink')) : ''
    const from = link ? [...abstracts.values()].find((x) => id(kidOf(x, 'styleLink')) === link) : a
    return from && id(from, 'abstractNumId')
  }
  const inUse = new Set([...used].map((u) => `${levelsAt(u.slice(0, u.lastIndexOf(':')))}${u.slice(u.lastIndexOf(':'))}`))
  const levels = (a: RNode | undefined) => new Set(kidsOf(a, 'lvl').map((l) => Number(id(l, 'ilvl') || 0)))
  root.c = root.c.flatMap((c) => {
    if (!isNode(c) || local(c.q) !== 'abstractNum') return [c]
    const key = id(c, 'abstractNumId')
    const before = had.get(key)
    if (!before) return nums.some((n) => abstractOf(n) === key) ? [c] : []
    const known = levels(before)
    const added = [...levels(c)].filter((l) => !known.has(l))
    return added.length && !added.some((l) => inUse.has(`${key}:${l}`)) ? [before] : [c]
  })
  pkg.setPart(rel.target, serialize(nodes))
  await asItWas(pkg, file, rel.target)
  if (linked || kidsOf(root, 'num').length > own.size) return
  // the part itself was made here
  await pkg.removeRels(mainPath, [rel.id])
  if (!file.has(rel.target)) {
    pkg.restore(rel.target)
    await pkg.setContentType(rel.target, null)
  }
  const rels = relsPathFor(mainPath)
  if (!file.has(rels) && !kidsOf(rootEl(parseRaw(await pkg.text(rels))), 'Relationship').length) pkg.restore(rels)
  for (const p of [rels, '[Content_Types].xml']) await asItWas(pkg, file, p)
}

/** `pkg`: the package a save is about to write (a copy of the document's), with its parts as they are saved */
export async function dropUnused(pkg: OpcPackage, mainPath: string): Promise<void> {
  if (!pkg.dirty) return
  const file = new OpcPackage(pkg.zip)
  const touched = (p: string) => pkg.changed(p) !== undefined || pkg.changed(relsPathFor(p)) !== undefined
  if (touched(mainPath) && file.has(mainPath)) await dropNotes(pkg, file, mainPath)
  await dropLists(pkg, file, mainPath)
  // the package's thumbnail is a picture of the first page as it was: it may show what was deleted since (as slides do)
  for (const part of pkg.paths()) {
    if (!(part === mainPath || /\/(header|footer)\d*\.xml$/i.test(part)) || pkg.changed(part) === undefined) continue
    if (file.has(part) && (await file.text(part)) === (await pkg.text(part))) continue
    await dropThumbnail(pkg)
    break
  }
  const cut: [part: string, ids: string[]][] = []
  for (const part of pkg.paths()) {
    if (!touched(part) || !pkg.has(relsPathFor(part))) continue
    const rels = await pkg.rels(part)
    if (!rels.size) continue
    const before = file.has(part) ? namedIn(await file.text(part)) : new Set<string>()
    const had = await file.rels(part)
    const now = namedIn(await pkg.text(part))
    // Of the file's relationships, those its XML named (many are never named: styles, numbering, settings…). Of the
    // ones added since, pictures and links, which are only ever there to be named.
    const unused = (r: Rel) => !now.has(r.id) && !ALWAYS_KEPT.test(r.type) && (had.has(r.id) ? before.has(r.id) : /\/(image|hyperlink)$/.test(r.type))
    const out = new Set([...rels.values()].filter(unused).map((r) => r.id))
    if (!out.size) continue
    // (a diagram's drawing is named by its data, not by the part that shows it)
    for (const id of await drawingsOf(pkg, rels, out)) out.add(id)
    cut.push([part, [...out]])
  }
  if (!cut.length) return
  await pkg.dropOrphaned(async () => {
    for (const [part, ids] of cut) await pkg.removeRels(part, ids)
  })
  // (a part that had no relationships part, and has none again, is as it was)
  for (const [part] of cut) {
    const rp = relsPathFor(part)
    if (pkg.has(rp) && !pkg.zip.has(rp) && !kidsOf(rootEl(parseRaw(await pkg.text(rp))), 'Relationship').length) pkg.setPart(rp, null)
  }
}

/**
 * What a file says of itself (`docProps/core.xml`): for what is made from it (a PDF's properties, a web page's title),
 * and what a save of an edited file says anew (`markSaved`).
 */
import { OpcPackage, relOfType } from './opc'
import { cleanLang } from './docx/structure'
import { el, escText, getAttr, kidOf, local, parseRaw, rootEl, serialize, isNode, removeKids, type RNode } from './raw'
import { BlobSource } from './source'
import { normalize, ZipArchive } from './zip'
import { rebuildZip } from './zipwrite'
import { kid, parseXml } from './xml'

export interface CoreProps {
  title?: string
  /** `dc:creator` */
  author?: string
  subject?: string
  keywords?: string
  /** `dc:language`, when it is a language tag */
  lang?: string
}

/** a text of one line, of a length a window's title or a PDF's property can take */
const line = (s: string | undefined) => s?.replace(/[\u0000-\u001f\u007f-\u009f\ufffe\uffff]+/g, ' ').trim().slice(0, 2000) || undefined

/** the properties of a package; none of one that has no such part, or a damaged one */
export async function coreProps(pkg: OpcPackage): Promise<CoreProps> {
  const path = 'docProps/core.xml'
  if (!pkg.has(path)) return {}
  try {
    const root = parseXml(await pkg.text(path))
    const of = (name: string) => line(kid(root, name)?.t)
    const out: CoreProps = { title: of('title'), author: of('creator'), subject: of('subject'), keywords: of('keywords'), lang: cleanLang(of('language')) }
    return Object.fromEntries(Object.entries(out).filter(([, v]) => v))
  } catch {
    return {}
  }
}

/** what a save says of itself: given by whoever asks for it, the library reads no clock and no user's name */
export interface SaveMark {
  time: Date
  /** who saves, when that is known */
  by?: string
  /** the file is a change whatever its parts say: the document was built from a source that was edited */
  edited?: boolean
}

const CORE_REL = 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties'
const CORE_TYPE = 'application/vnd.openxmlformats-package.core-properties+xml'
const NS = {
  cp: 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
  dcterms: 'http://purl.org/dc/terms/',
  xsi: 'http://www.w3.org/2001/XMLSchema-instance',
}
/** the statistics of `docProps/app.xml`, which only the application that lays the document out knows after an edit */
const STALE = new Set(['Pages', 'Words', 'Characters', 'CharactersWithSpaces', 'Lines', 'Paragraphs', 'Slides', 'Notes', 'HiddenSlides', 'MMClips'])

/** the names (normalized) of the parts of `file` that `opened` does not have the same, and of those it has no more */
async function changedParts(file: Blob, opened: ZipArchive): Promise<Set<string>> {
  const keys = (zip: ZipArchive) => new Map(zip.list().filter((e) => !/[/\\]$/.test(e.name)).map((e) => [normalize(e.name), `${e.crc}.${e.size}`]))
  const was = keys(opened)
  const is = keys(await ZipArchive.open(new BlobSource(file)))
  return new Set([...was.keys(), ...is.keys()].filter((name) => was.get(name) !== is.get(name)))
}

/**
 * `file`, a save of the document opened from `opened`, saying when it was changed and by whom: `modified`,
 * `lastModifiedBy` and `revision` of its core properties, and no counts of pages or words from before the change.
 * A save that changes nothing is returned as it is. `from`: the save the change is looked for in, where `file` is that
 * one with more done to it that is no edit (the marks of the editor taken out).
 */
export async function markSaved(file: Blob, opened: ZipArchive, mark: SaveMark, from = file): Promise<Blob> {
  if (Number.isNaN(mark.time.getTime())) throw new RangeError('The time of a save is not a date')
  const names = await changedParts(file, opened)
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(file)))
  const dated = { at: mark.time, names, like: opened }
  // (a writer may have written a part again as it was, which dated its entry by the clock)
  if (!mark.edited && !(from === file ? names : await changedParts(from, opened)).size) return rebuildZip(pkg.zip, new Map(), file.type, { dated })
  const rels = await pkg.rels('')
  const core = relOfType(rels, 'core-properties')?.target ?? 'docProps/core.xml'
  await markCore(pkg, core, mark, !relOfType(rels, 'core-properties'))
  const app = relOfType(rels, 'extended-properties')?.target
  if (app) await dropCounts(pkg, app)
  for (const part of [core, app, '[Content_Types].xml', '_rels/.rels']) if (part && pkg.changed(part) !== undefined) names.add(normalize(part))
  return pkg.save(file.type, dated)
}

async function markCore(pkg: OpcPackage, path: string, mark: SaveMark, unrelated: boolean): Promise<void> {
  const had = pkg.has(path)
  let nodes
  let root: RNode | undefined
  try {
    nodes = parseRaw(had ? await pkg.text(path) : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="${NS.cp}" xmlns:dcterms="${NS.dcterms}" xmlns:xsi="${NS.xsi}"></cp:coreProperties>`)
    root = rootEl(nodes)
  } catch {
    // (a damaged part stays as it is: a save does not fail for what the file says of itself)
  }
  if (!nodes || !root || local(root.q) !== 'coreProperties') return
  const top = root
  const set = (q: string, value: string, attrs: Record<string, string> = {}) => {
    let node = kidOf(top, local(q))
    if (!node) {
      top.c.push((node = el(q, attrs)))
      top.self = false
    }
    node.c = [escText(value)]
    node.self = false
  }
  /** declares `prefix` on an element to be added, where the root does not */
  const ns = (...prefixes: (keyof typeof NS)[]) => Object.fromEntries(prefixes.filter((p) => getAttr(top, `xmlns:${p}`) !== NS[p]).map((p) => [`xmlns:${p}`, NS[p]]))
  // (`xsi:type` names the prefix `dcterms`, which the element therefore has)
  set('dcterms:modified', mark.time.toISOString().replace(/\.\d+Z$/, 'Z'), { ...ns('dcterms', 'xsi'), 'xsi:type': 'dcterms:W3CDTF' })
  // (255 characters, and no half of one that is two code units)
  const by = line(mark.by)?.slice(0, 255).replace(/[\ud800-\udbff]$/, '').trimEnd()
  if (by) set('cp:lastModifiedBy', by, ns('cp'))
  // (the name of whoever changed it before would say that they made this change, at this time)
  else removeKids(top, 'lastModifiedBy')
  const revision = kidOf(top, 'revision')
  const n = /^\s*(\d{1,9})\s*$/.exec(revision?.c.join('') ?? '')
  if (revision && n && +n[1] > 0) revision.c = [String(+n[1] + 1)]
  pkg.setPart(path, serialize(nodes))
  if (unrelated) await pkg.addRel('', CORE_REL, path)
  // (a part nothing relates to may have no content type either: without one the package is not valid)
  if (!had || unrelated) await pkg.setContentType(path, CORE_TYPE)
}

async function dropCounts(pkg: OpcPackage, path: string): Promise<void> {
  if (!pkg.has(path)) return
  try {
    const nodes = parseRaw(await pkg.text(path))
    const root = rootEl(nodes)
    if (!root) return
    const kept = root.c.filter((c) => !(isNode(c) && STALE.has(local(c.q))))
    if (kept.length === root.c.length) return
    root.c = kept
    pkg.setPart(path, serialize(nodes))
  } catch {
    // (as above)
  }
}

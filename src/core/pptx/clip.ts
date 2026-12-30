/**
 * Shapes on their way through the clipboard: their XML as a slide has it, and the parts it names (pictures, media,
 * charts with their workbooks, SmartArt), so that they can be pasted into another deck.
 *
 * What is read back is a stranger's: nothing of it is taken that was not looked at here. XML has to be well formed, a
 * part has to be of a kind a shape names, with the content type of that kind, a name is made here, and a link leads
 * only where a link of a document may. What the deck pasted into has already (an embedded object, a link to a file or
 * to a slide) is taken as it is: that is what a cut and a paste in one deck bring back.
 *
 * Whatever is not brought takes the element naming it with it (`relink`): a file never names a relationship it has not.
 */
import { hash128Bytes, hexOf } from '../hash'
import { dirOf, relativeTarget, relsPathFor } from '../opc'
import { escAttr, getAttr, isNode, kidOf, kidsOf, local, parseRaw, rootEl, serialize, setAttr, type RChild, type RNode } from '../raw'
import { openHref } from '../url'
import { relPrefixes } from './prune'
import type { PptxPresentation } from './parser'
import type { ShapeClip, ClipPart, ClipRel } from './types'

/** all the parts of one copy, at most */
export const MAX_CLIP_BYTES = 32 * 1024 * 1024
const MAX_PARTS = 300
export const MAX_CLIP_SHAPES = 2000

const OFFICE = 'application/vnd.openxmlformats-officedocument.'
const MS = 'application/vnd.ms-office.'

interface Kind {
  dir: string
  /** the content types a part of this kind has, each with the extension it is stored under */
  types: Record<string, string>
}

const PICTURES: Record<string, string> = {
  'image/png': 'png', 'image/jpeg': 'jpg', 'image/gif': 'gif', 'image/bmp': 'bmp', 'image/svg+xml': 'svg',
  'image/webp': 'webp', 'image/tiff': 'tiff', 'image/x-emf': 'emf', 'image/x-wmf': 'wmf',
  // (what some programs write for the same)
  'image/jpg': 'jpg', 'image/pjpeg': 'jpg', 'image/x-png': 'png', 'image/x-ms-bmp': 'bmp', 'image/tif': 'tiff', 'image/emf': 'emf', 'image/wmf': 'wmf',
}
const SOUND_AND_FILM: Record<string, string> = {
  'video/mp4': 'mp4', 'video/quicktime': 'mov', 'video/x-ms-wmv': 'wmv', 'video/avi': 'avi', 'video/mpeg': 'mpg', 'video/webm': 'webm',
  'audio/mpeg': 'mp3', 'audio/mp4': 'm4a', 'audio/wav': 'wav', 'audio/x-wav': 'wav', 'audio/x-ms-wma': 'wma', 'audio/ogg': 'ogg',
}
const xmlKind = (dir: string, type: string): Kind => ({ dir, types: { [type]: 'xml' } })

/** by the last word of the relationship's type: what a shape, or a part of one, may bring with it */
const KINDS: Record<string, Kind> = {
  image: { dir: 'ppt/media', types: PICTURES },
  hdphoto: { dir: 'ppt/media', types: { 'image/vnd.ms-photo': 'wdp' } },
  video: { dir: 'ppt/media', types: SOUND_AND_FILM },
  audio: { dir: 'ppt/media', types: SOUND_AND_FILM },
  media: { dir: 'ppt/media', types: SOUND_AND_FILM },
  chart: xmlKind('ppt/charts', OFFICE + 'drawingml.chart+xml'),
  chartEx: xmlKind('ppt/charts', MS + 'chartex+xml'),
  chartStyle: xmlKind('ppt/charts', MS + 'chartstyle+xml'),
  chartColorStyle: xmlKind('ppt/charts', MS + 'chartcolorstyle+xml'),
  chartUserShapes: xmlKind('ppt/drawings', OFFICE + 'drawingml.chartshapes+xml'),
  themeOverride: xmlKind('ppt/theme', OFFICE + 'themeOverride+xml'),
  package: { dir: 'ppt/embeddings', types: { [OFFICE + 'spreadsheetml.sheet']: 'xlsx' } },
  diagramData: xmlKind('ppt/diagrams', OFFICE + 'drawingml.diagramData+xml'),
  diagramLayout: xmlKind('ppt/diagrams', OFFICE + 'drawingml.diagramLayout+xml'),
  diagramQuickStyle: xmlKind('ppt/diagrams', OFFICE + 'drawingml.diagramStyle+xml'),
  diagramColors: xmlKind('ppt/diagrams', OFFICE + 'drawingml.diagramColors+xml'),
  diagramDrawing: xmlKind('ppt/diagrams', MS + 'drawingml.diagramDrawing+xml'),
  // ink, and the notes programs keep on a shape
  customXml: xmlKind('ppt/ink', 'application/inkml+xml'),
  tags: xmlKind('ppt/tags', OFFICE + 'presentationml.tags+xml'),
  // an embedded object, and any part of a type not listed for its kind: taken only from the deck pasted into, which
  // has it already
  oleObject: { dir: 'ppt/embeddings', types: {} },
}
const REL_TYPE = /^http:\/\/(schemas\.openxmlformats\.org|schemas\.microsoft\.com|purl\.oclc\.org)\/[\w./-]+$/
const wordOf = (type: string) => type.slice(type.lastIndexOf('/') + 1)
const kindOf = (type: string): Kind | undefined => (REL_TYPE.test(type) && Object.hasOwn(KINDS, wordOf(type)) ? KINDS[wordOf(type)] : undefined)
const isLink = (type: string) => REL_TYPE.test(type) && wordOf(type) === 'hyperlink'
const isMedia = (kind: Kind) => kind.dir === 'ppt/media'
const isSlide = (type: string) => REL_TYPE.test(type) && wordOf(type) === 'slide'
const extensionOf = (name: string) => /\.([A-Za-z0-9]{1,8})$/.exec(name)?.[1].toLowerCase()

/** what tells a slide from any other: the number PowerPoint gives each one it makes, else all it says */
async function slideMark(pres: PptxPresentation, path: string): Promise<string> {
  const xml = await pres.pkg.text(path)
  const made = /<(?:[\w.-]+:)?creationId\b[^>]*\bval="(\d+)"/.exec(xml)?.[1]
  return made ? `id ${made}` : `xml ${hexOf(hash128Bytes(new TextEncoder().encode(xml)), 32)}`
}

// ---------------------------------------------------------------- what names a relationship

/** a link, or a sound or film named for playing: nothing without what it names */
const LINK = /^(hlink(Click|Hover|MouseOver)|videoFile|audioFile|quickTimeFile|wavAudioFile|audioCd|snd)$/
/** what a frame, a picture or ink is made of: without it there is none */
const ESSENTIAL = /^(chart|relIds|oleObj|contentPart)$/
/** what may not stand empty once what it held is gone */
const HOLDER = /^(ext|extLst|custDataLst|imgProps|Choice|Fallback)$/

/**
 * Gives every relationship id below `root` (`root` too) what `to` says it is now. Where it says nothing, the element
 * that names it goes, and with what a chart, a diagram, an object, a picture or ink is made of, the whole of that.
 * `keep`: whether `root` itself is left; `whole`: whether nothing went.
 */
export async function relink(root: RNode, prefixes: Set<string>, to: (rid: string) => Promise<string | undefined>): Promise<{ keep: boolean; whole: boolean }> {
  let whole = true
  /** pictures that lost what they show */
  const blind = new Set<RNode>()
  /** `gone`: it goes; `broken`: so does the frame or picture it is part of */
  const walk = async (n: RNode): Promise<'kept' | 'gone' | 'broken'> => {
    const name = local(n.q)
    // (a link that runs a program or a macro is not taken from a clipboard)
    if (LINK.test(name) && /program|macro|ole/i.test(getAttr(n, 'action') ?? '')) return ((whole = false), 'gone')
    for (const m of [...n.a.matchAll(/([\w.-]+):([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)]) {
      const rid = m[3] ?? m[4] ?? ''
      if (!prefixes.has(m[1]) || !rid) continue
      const now = await to(rid)
      if (now !== undefined) {
        setAttr(n, `${m[1]}:${m[2]}`, now)
        continue
      }
      whole = false
      if (name === 'blip') {
        setAttr(n, `${m[1]}:${m[2]}`, undefined)
        // (a picture linked to a file elsewhere keeps the one it holds)
        if (m[2] !== 'link') blind.add(n)
      } else return ESSENTIAL.test(name) && name !== 'contentPart' ? 'broken' : 'gone'
    }
    const kept: RChild[] = []
    let lost = false
    let broken = false
    for (const c of n.c) {
      const what = isNode(c) ? await walk(c) : 'kept'
      if (what === 'kept') kept.push(c)
      else lost = true
      if (what === 'broken') broken = true
    }
    n.c = kept
    if (name === 'pic' && blind.has(kidOf(kidOf(n, 'blipFill'), 'blip')!)) return 'gone'
    if (broken) return name === 'graphicFrame' || name === 'pic' ? 'gone' : 'broken'
    if (lost && HOLDER.test(name) && !kept.some(isNode)) return 'gone'
    // (a branch that is gone leaves a choice that says nothing)
    if (lost && name === 'AlternateContent') return 'gone'
    return 'kept'
  }
  const what = await walk(root)
  return { keep: what === 'kept', whole }
}

// ---------------------------------------------------------------- XML of a stranger

const NAME = '[A-Za-z_][\\w.-]*(?::[A-Za-z_][\\w.-]*)?'
const TOKEN = new RegExp(
  `<!--(?:(?!--)[\\s\\S])*-->|<\\?[^<>]*\\?>|<!\\[CDATA\\[(?:(?!\\]\\]>)[\\s\\S])*\\]\\]>|<(/?)(${NAME})((?:\\s+${NAME}\\s*=\\s*(?:"[^<"]*"|'[^<']*'))*)\\s*(/?)>|[^<]+`,
  'y',
)
const BAD_AMP = /&(?!(?:amp|lt|gt|quot|apos|#\d+|#x[\da-fA-F]+);)/
// (what XML 1.0 has no place for)
const BAD_CHAR = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/

/** whether `xml` is one well-formed element (with what may stand before and after one), with no document type */
export function wellFormed(xml: string): boolean {
  if (typeof xml !== 'string' || BAD_CHAR.test(xml)) return false
  const open: string[] = []
  let roots = 0
  TOKEN.lastIndex = xml.charCodeAt(0) === 0xfeff ? 1 : 0
  while (TOKEN.lastIndex < xml.length) {
    const m = TOKEN.exec(xml)
    if (!m) return false
    const [all, close, name, attrs, self] = m
    if (all.startsWith('<!') || all.startsWith('<?')) continue
    if (name === undefined) {
      if (BAD_AMP.test(all) || (!open.length && all.trim())) return false
      continue
    }
    if (close) {
      if (attrs || self || open.pop() !== name) return false
      continue
    }
    if (BAD_AMP.test(attrs)) return false
    const names = [...attrs.matchAll(new RegExp(`(${NAME})\\s*=\\s*(?:"[^"]*"|'[^']*')`, 'g'))].map((a) => a[1])
    if (new Set(names).size !== names.length) return false
    if (!open.length) roots++
    if (!self && open.push(name) > 200) return false
  }
  return roots === 1 && !open.length
}

// ---------------------------------------------------------------- what is copied

/**
 * The relationships `ids` of the part `from` and the parts they lead to, for the clipboard; one a shape may not bring
 * with it is left out, and `short` names those of `ids` that a paste cannot bring whole. Null when all of it is too
 * much for a clipboard.
 */
export async function clipRels(pres: PptxPresentation, from: string, ids: Iterable<string>): Promise<{ rels: Record<string, ClipRel>; parts: ClipPart[]; short: Set<string> } | null> {
  const parts: ClipPart[] = []
  const at = new Map<string, number>()
  /** parts that do not get all they name */
  const lacking = new Set<number>()
  let bytes = 0
  const relOf = async (r: { type: string; target: string; external: boolean }, holder: string): Promise<ClipRel | undefined | null> => {
    // (a link to a file is taken by a deck that links there already: see `clipWriter`)
    if (r.external) return (isLink(r.type) ? openHref(r.target) : REL_TYPE.test(r.type)) ? { type: r.type, url: r.target } : undefined
    if (!pres.pkg.has(r.target)) return
    // (a slide that names itself is another once that shape is cut: nothing would tell it)
    if (isSlide(r.type)) return r.target === holder ? undefined : { type: r.type, slide: r.target, mark: await slideMark(pres, r.target) }
    const kind = kindOf(r.type)
    if (!kind) return
    const had = at.get(r.target)
    if (had !== undefined) return { type: r.type, part: had }
    const type = (await pres.pkg.contentType(r.target)) ?? ''
    const data = new Uint8Array(await (await pres.pkg.blob(r.target)).arrayBuffer())
    bytes += data.length
    if (bytes > MAX_CLIP_BYTES || parts.length >= MAX_PARTS) return null
    const part: ClipPart = { type, name: r.target, data, rels: [] }
    const n = parts.push(part) - 1
    at.set(r.target, n)
    const own = new Set<string>()
    for (const c of (await pres.pkg.rels(r.target)).values()) {
      const rel = await relOf(c, r.target)
      if (rel === null) return null
      if (rel) part.rels.push([c.id, rel])
      if (rel) own.add(c.id)
      if (!rel || ('part' in rel && lacking.has(rel.part))) lacking.add(n)
    }
    return { type: r.type, part: n }
  }
  const rels: Record<string, ClipRel> = {}
  const short = new Set<string>()
  const held = await pres.pkg.rels(from)
  for (const id of ids) {
    const r = held.get(id)
    const rel = r && (await relOf(r, from))
    if (rel === null) return null
    if (rel) rels[id] = rel
    if (!rel || ('part' in rel && lacking.has(rel.part))) short.add(id)
  }
  return { rels, parts, short }
}

// ---------------------------------------------------------------- what is pasted

/** whether `clip` (from a clipboard, or a room) has the shape of one, within its bounds */
export function readableClip(x: unknown): x is ShapeClip {
  const obj = (v: unknown): v is Record<string, unknown> => !!v && typeof v === 'object' && !Array.isArray(v)
  const rel = (v: unknown, n: number) =>
    obj(v) && typeof v.type === 'string' &&
    (typeof v.url === 'string' || (typeof v.slide === 'string' && typeof v.mark === 'string') || (Number.isInteger(v.part) && (v.part as number) >= 0 && (v.part as number) < n))
  if (!obj(x) || x.v !== 1 || !Array.isArray(x.shapes) || !Array.isArray(x.parts) || !obj(x.rels) || !obj(x.ns)) return false
  const { shapes, parts, rels, ns } = x as unknown as ShapeClip
  if (shapes.length > MAX_CLIP_SHAPES || parts.length > MAX_PARTS || !Array.from(shapes).every((s) => typeof s === 'string')) return false
  let bytes = shapes.reduce((n, s) => n + s.length, 0)
  for (const p of Array.from(parts)) {
    if (!obj(p) || typeof p.type !== 'string' || typeof p.name !== 'string' || !(p.data instanceof Uint8Array) || !Array.isArray(p.rels)) return false
    bytes += p.data.length
    if (!Array.from(p.rels).every((r) => Array.isArray(r) && typeof r[0] === 'string' && /^[\w.-]+$/.test(r[0]) && rel(r[1], parts.length))) return false
  }
  return bytes <= MAX_CLIP_BYTES && Object.values(rels).every((r) => rel(r, parts.length)) && Object.entries(ns).every(([p, u]) => /^[A-Za-z_][\w.-]*$/.test(p) && typeof u === 'string' && /^[^<>"'&\s]+$/.test(u))
}

/**
 * Puts into the package what the relationship `rel` of a clip leads to, and relates `from` to it; returns the id, or
 * nothing when it is nothing a shape may bring. `tag` names this paste, and the same on every copy of a room: a chart
 * or a diagram is the pasted shape's own, a picture is one however often it is pasted. `lost` is told what a part
 * came without.
 */
export function clipWriter(pres: PptxPresentation, clip: ShapeClip, tag: string, lost: () => void) {
  const done = new Map<number, Promise<string | undefined>>()
  const decoder = new TextDecoder()
  const pkg = pres.pkg

  /** whether the deck has this very part, under this name */
  const has = async (part: ClipPart): Promise<boolean> => {
    if (!part.name.startsWith('ppt/') || part.name.includes('..') || !pkg.has(part.name) || (await pkg.contentType(part.name)) !== part.type) return false
    const held = new Uint8Array(await (await pkg.blob(part.name)).arrayBuffer())
    return held.length === part.data.length && held.every((b, i) => b === part.data[i])
  }
  // the links to files the deck has, read once, when one is asked for
  let linked: Promise<Set<string>> | undefined
  const linksThere = () =>
    (linked ??= (async () => {
      const out = new Set<string>()
      for (const path of pkg.paths()) {
        const m = /^(ppt\/(?:.*\/)?)_rels\/([^/]+)\.rels$/.exec(path)
        if (m) for (const r of (await pkg.rels(m[1] + m[2])).values()) if (r.external) out.add(`${r.type} ${r.target}`)
      }
      return out
    })())

  const write = async (n: number, type: string, kind: Kind, above: number[]): Promise<string | undefined> => {
    const part = clip.parts[n]
    const word = wordOf(type)
    const known = Object.hasOwn(kind.types, part.type)
    // (of a type no stranger may bring: the deck has that very file, or it stays out)
    const held = !known && (await has(part))
    if (!known && !held) return
    // (under the extension it had, where that is one of its kind)
    const was = extensionOf(part.name)
    const ext = !known ? (was ?? 'bin') : was && Object.values(kind.types).some((e) => e === was || `${e}` === was.replace(/^jpeg$/, 'jpg').replace(/^tif$/, 'tiff')) ? was : kind.types[part.type]
    const xml = ext === 'xml' ? decoder.decode(part.data) : undefined
    if (xml !== undefined && !wellFormed(xml)) return
    if (isMedia(kind)) {
      // the part it was copied from, where that is the same file still: the same deck, or one saved from it
      if (part.name.startsWith(kind.dir + '/') && (await has(part))) return part.name
      const path = pkg.contentName(kind.dir, 'media', part.data, ext)
      pkg.setPart(path, part.data)
      await pkg.ensureDefaultType(ext, part.type)
      return path
    }
    const path = `${kind.dir}/${word}-${hexOf(hash128Bytes(new TextEncoder().encode(`${tag}\n${n}`)), 16)}.${ext}`
    const ids: [string, string, string, boolean][] = []
    for (const [id, rel] of part.rels) {
      const to = await lead(rel, [...above, n])
      if (to) ids.push([id, rel.type, to.to, to.external])
      else lost()
    }
    let data = part.data
    if (xml !== undefined) {
      // what it names and has no relationship to goes (a chart keeps the values it has of a workbook that is not there)
      const nodes = parseRaw(xml)
      const root = rootEl(nodes)!
      const names = new Set(ids.map((i) => i[0]))
      const { whole } = await relink(root, relPrefixes(xml), async (rid) => (names.has(rid) ? rid : undefined))
      if (!whole) {
        lost()
        data = new TextEncoder().encode(serialize(nodes))
      }
    }
    pkg.setPart(path, data)
    if (xml !== undefined) await pkg.setContentType(path, part.type)
    else if (ext === 'xlsx') await pkg.ensureDefaultType(ext, part.type)
    else await pkg.setContentType(path, part.type)
    if (ids.length) await writeRels(pkg, path, ids)
    return path
  }

  /** where `rel` leads in this deck */
  const lead = async (rel: ClipRel, above: number[]): Promise<{ to: string; external: boolean } | undefined> => {
    if ('url' in rel) {
      const safe = isLink(rel.type) ? openHref(rel.url) : REL_TYPE.test(rel.type) && (await linksThere()).has(`${rel.type} ${rel.url}`)
      return safe ? { to: rel.url, external: true } : undefined
    }
    if ('slide' in rel) {
      if (!isSlide(rel.type)) return
      // (the one of that name first: two slides may say the same)
      const paths = pres.meta.slides.map((s) => s.path)
      for (const p of [...paths.filter((p) => p === rel.slide), ...paths.filter((p) => p !== rel.slide)]) if ((await slideMark(pres, p)) === rel.mark) return { to: p, external: false }
      return
    }
    const kind = kindOf(rel.type)
    // (parts that lead back to one another are none a file has, and would be waited for without end)
    if (!kind || above.includes(rel.part)) return
    let p = done.get(rel.part)
    if (!p) done.set(rel.part, (p = write(rel.part, rel.type, kind, above)))
    const to = await p
    return to ? { to, external: false } : undefined
  }

  return async (from: string, rel: ClipRel): Promise<{ id: string; target: string } | undefined> => {
    const to = await lead(rel, [])
    return to ? { id: await pkg.addRel(from, rel.type, to.to, to.external), target: to.to } : undefined
  }
}

/** the relationships of a part just made, under the ids the part names them by */
async function writeRels(pkg: PptxPresentation['pkg'], part: string, rels: [string, string, string, boolean][]) {
  const nodes = parseRaw('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')
  const root = rootEl(nodes)!
  for (const [id, type, to, external] of rels) {
    if (kidsOf(root, 'Relationship').some((r) => getAttr(r, 'Id') === id)) continue
    const node = { q: 'Relationship', a: ` Id="${escAttr(id)}" Type="${escAttr(type)}"`, c: [], self: true }
    setAttr(node, 'Target', external ? to : relativeTarget(dirOf(part), to))
    if (external) setAttr(node, 'TargetMode', 'External')
    root.c.push(node)
  }
  root.self = false
  pkg.setPart(relsPathFor(part), serialize(nodes))
}

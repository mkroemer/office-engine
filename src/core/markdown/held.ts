/**
 * What a Markdown file can hold of a document: a flat list of units, one for each paragraph (or table) of the document
 * the file opens as. The reader of a file makes them of its tree (`unitsOfSource`), the save makes them of the edited
 * document (`unitsOfDoc`), and a saved text is right when it reads as the same units as the document (`same`).
 * Everything a document may hold besides (colors, sizes, alignment, merged cells…) is left out here, on purpose.
 */
import { cleanAddress, cleanAlt } from '../docx/away'
import { diagramAlt, FENCE_LANG, renderDiagrams, type DiagramImage, type DiagramLang } from '../diagram'
import type { Block as DocBlock, Inline as DocInline, Paragraph, Table } from '../docx/types'
import { hash128, hexOf } from '../hash'
import { dataPicture } from '../htmlimport'
import { bare, safeHref } from '../url'
import { parseSource, type Source } from './blocks'
import { normalizeLabel, TAG } from './inline'
import type { Block, Construct, Inline } from './tree'

export const BOLD = 1
export const ITALIC = 2
export const STRIKE = 4
export const CODE = 8
export const SUP = 16
export const SUB = 32

export interface Run {
  /** the text; "\n" alone is a hard line break */
  t: string
  m: number
  href?: string
  math?: { tex: string; delim: '$' | '$$' }
  /** a picture: which one, by what it shows (see `PictureIds`) */
  pic?: number
  /** the address of a picture that is not in the document, as it is named (see `away` of `Inline`) */
  at?: string
  /** an address the source has in angle brackets, and it stays in them */
  angle?: boolean
  /** the mark of a footnote of the file: its number (the text is the mark as written, `[^label]`: a label is one in any case) */
  note?: number
  /** what is written for it as it is: the construct of the file it is */
  raw?: string
  alt?: string
  /**
   * Which constructs of the file it was read from show as this text (their `id`s, with spaces between). It goes where
   * the text goes; text typed anew has none of its own. A save writes a construct by this, never by what it looks like.
   */
  mk?: string
  /** a link written with a title, a reference or brackets of its own: the construct (set by the save, from `mk`) */
  link?: Construct
}

/** where a unit stands in a list and in quotes */
interface Place {
  /** quotes around it */
  q: number
  /** list items around it, its own included */
  depth: number
}

export type Unit =
  | (Place & {
      k: 'text'
      /** heading level (0: none) */
      h: number
      /** the list it is an item of: none, bullets, numbers */
      list: 0 | 1 | 2
      /** the number an item of a numbered list shows */
      num: number
      runs: Run[]
    })
  | (Place & { k: 'code'; lang: string; text: string })
  | (Place & { k: 'rule' })
  | { k: 'table'; q: 0; depth: 0; align: string[]; rows: Run[][][] }

/** a unit of a file, and where it stands there */
export type SourceUnit = Unit & {
  /** its first and last line */
  from: number
  to: number
  /** the number the editor gives its (first) paragraph, counted from 1 in reading order */
  pid: number
  /** how many paragraphs it is */
  paras: number
  /** what its text holds that is more than text */
  made: Construct[]
  /** the quotes ("q") and list items ("l") around it, the outermost first */
  around: string
  /** a heading the file has over two lines with a hard break between, which a heading of the document does not say */
  broke?: boolean
  /** an item whose first line is also the first line of the block it begins with (`- ```sh`) */
  shares?: boolean
  /** an item: the list it is one of */
  listId?: object
  /** an item of a numbered list: the number its list starts at */
  start?: number
  /** a drawn diagram (a paragraph of one picture): its drawing */
  image?: DiagramImage
  /** pictures of the file it holds, as they are written there: alt and address */
  pictures?: { pic: number; alt: string; src: string }[]
}

/** the deepest quote a document can say (see QUOTE_SPACE: a border's space ends at 31 points) */
const MAX_QUOTE = 25

/** a raster picture of a data: URL: the only kind a document is given */
export const DATA_PICTURE = /^data:image\/(png|jpe?g|gif|bmp|webp);base64,/i

// ---------------------------------------------------------------- runs as a file can hold them

/** whether an entry of `settle` is white space: each is all of it or none */
const space = (t: string) => t[0] === ' ' || t[0] === '\t'
const PARTS = /\n|[ \t\r]+|[^\n \t\r]+/g

/** the marks a paragraph's style gives all of it, which its runs need not say (and a file cannot take off) */
const given = (h: number) => (h >= 5 ? ITALIC : h ? BOLD : 0)

/**
 * Runs as they compare: white space takes only the marks both its neighbours have (`**a **` cannot be written), none
 * stands at the ends of a paragraph or beside a hard break, and runs that look alike are one.
 */
export function settle(runs: Run[], drop = 0): Run[] {
  // one entry a stretch of white space, a stretch of anything else, a break, a formula or a picture
  const chars: Run[] = []
  for (const r of runs) {
    if (r.math || r.pic !== undefined) chars.push({ ...r, m: 0 })
    else {
      const href = r.href
      for (const [t] of r.t.matchAll(PARTS)) chars.push(t === '\n' ? { t, m: 0 } : { t: t.includes('\r') ? t.replace(/\r/g, ' ') : t, m: r.m & ~drop, ...(href ? { href } : {}), ...(r.mk ? { mk: r.mk } : {}), ...(r.note ? { note: r.note } : {}) })
    }
  }
  // the spaces at the ends and beside a break
  const kept: Run[] = []
  for (let i = 0; i < chars.length; i++) {
    const c = chars[i]
    if (space(c.t) && (!kept.length || kept[kept.length - 1].t === '\n')) continue
    if (c.t === '\n') while (kept.length && space(kept[kept.length - 1].t)) kept.pop()
    kept.push(c)
  }
  while (kept.length && (space(kept[kept.length - 1].t) || kept[kept.length - 1].t === '\n')) kept.pop()
  // (a formula and a footnote's mark say no link: a space beside them is of the link of the text beyond them)
  const within = (r: Run | undefined) => !!r && (!!r.math || !!r.note || space(r.t))
  let before: Run | undefined
  let next = 0
  for (let i = 0; i < kept.length; ) {
    if (!space(kept[i].t)) {
      if (!within(kept[i])) before = kept[i]
      i++
      continue
    }
    let j = i
    while (j < kept.length && space(kept[j].t)) j++
    const a = kept[i - 1]
    const b = kept[j]
    for (next = Math.max(next, j); within(kept[next]); ) next++
    const [left, right] = kept[i].href ? [before, kept[next]] : [a, b]
    for (let k = i; k < j; k++) {
      // (in a code span a space is a space of code)
      // (a space is of a link only when it was: two links to one address stay two)
      const own = kept[k].href
      const mk = shared(kept[k].mk, left?.mk, right?.mk)
      kept[k] = { t: kept[k].t, m: a.m & b.m, ...(own && left?.href === own && right?.href === own ? { href: own } : {}), ...(mk ? { mk } : {}) }
    }
    i = j
  }
  const out: Run[] = []
  for (const c of kept) {
    const last = out[out.length - 1]
    if (last && !c.math && !last.math && c.pic === undefined && last.pic === undefined && last.t !== '\n' && c.t !== '\n' && last.m === c.m && last.href === c.href && last.mk === c.mk) last.t += c.t
    else out.push({ ...c })
  }
  return out
}

/** the marks in all of the three */
function shared(own?: string, a?: string, b?: string): string | undefined {
  if (!own || !a || !b) return undefined
  if (own === a && own === b) return own
  const [x, y] = [a.split(' '), b.split(' ')]
  return own.split(' ').filter((id) => x.includes(id) && y.includes(id)).join(' ') || undefined
}

/** which text of a unit carries which marks: what `same` does not compare */
export function marksKey(u: Unit): string {
  const lists = u.k === 'text' ? [u.runs] : u.k === 'table' ? u.rows.flat() : []
  let out = ''
  lists.forEach((runs, list) => {
    let at = 0
    let last: [string, number, number] | undefined
    for (const r of runs) {
      const n = r.math || r.pic !== undefined ? 1 : r.t.length
      if (r.mk) {
        // (a copy pasted stands for what the file's own does: see `constructOf`)
        const mk = r.mk.replace(/~[\da-z]+/g, '')
        if (last && last[0] === mk && last[2] === at) last[2] += n
        else {
          if (last) out += `${list}:${last.join()};`
          last = [mk, at, at + n]
        }
      }
      at += n
    }
    if (last) out += `${list}:${last.join()};`
  })
  return out
}

/** whether two units are the same to a file; `numbers`: the numbers their items show count too */
export function same(a: Unit, b: Unit, numbers = true): boolean {
  if (a.k !== b.k || a.q !== b.q || a.depth !== b.depth) return false
  return key(a, numbers) === key(b, numbers)
}

/** runs as they are told apart: a link an address makes of itself, written bare, is the text to a file */
function runKey(runs: Run[]): string {
  const out: unknown[][] = []
  let text: unknown[] | undefined
  for (const r of runs) {
    if (r.math || r.pic !== undefined) {
      out.push(r.math ? [r.math.delim, r.math.tex] : [r.pic, r.alt ?? '', r.href ?? ''])
      text = undefined
      continue
    }
    // (a footnote's mark is not the text that reads like it)
    if (r.note) {
      out.push(['^', normalizeLabel(r.t), r.m])
      text = undefined
      continue
    }
    const href = r.href && !bare(r.t, r.href) ? r.href : ''
    if (text && r.t !== '\n' && text[0] !== '\n' && text[1] === r.m && text[2] === href) text[0] += r.t
    else out.push((text = [r.t, r.m, href]))
  }
  return JSON.stringify(out)
}

export function key(u: Unit, numbers = true): string {
  const at = `${u.k} ${u.q} ${u.depth} `
  if (u.k === 'text') return at + `${u.h} ${u.list} ${numbers && u.list === 2 ? u.num : 0} ${runKey(u.runs)}`
  if (u.k === 'code') return at + JSON.stringify([u.lang, u.text])
  if (u.k === 'table') return at + JSON.stringify(u.align) + u.rows.map((r) => r.map(runKey).join()).join(';')
  return at
}

/** a text paragraph of nothing is none: a file has no way to say it (an empty list item is one) */
export const nothing = (u: Unit) => u.k === 'text' && !u.list && !u.runs.length

// ---------------------------------------------------------------- of a file

const drawn = new Map<string, DiagramImage[] | null>()

/** the pictures of a diagram's source, or null when it cannot be drawn (and is shown as code) */
function diagrams(lang: DiagramLang, src: string): DiagramImage[] | null {
  const id = `${lang}\n${src}`
  let out = drawn.get(id)
  if (out === undefined) {
    try {
      out = renderDiagrams(lang, src)
    } catch {
      out = null
    }
    if (drawn.size > 50) drawn.clear()
    drawn.set(id, out)
  }
  return out
}

export interface SourceUnits {
  units: SourceUnit[]
  source: Source
  /** the constructs that runs are marked with, by their `id` */
  marked: Map<string, Construct>
  /** the footnotes, by their numbers */
  notes: SourceNote[]
}

/** a footnote of a file */
export interface SourceNote {
  /** `[^label]`, as it is defined */
  mark: string
  /** how each of its marks is written, in the order of the text, and the paragraph (`pid`) of its unit */
  marks: { t: string; pid: number }[]
  /** the mark of the runs that show it (see `Run.mk`), without which of them it is */
  id: string
  /** its first and last line */
  from: number
  to: number
  units: SourceUnit[]
}

/** the mark of the `n`th run that shows the footnote: each has one of its own, so that two that touch are two */
const noteMark = (note: SourceNote, n: number) => `${note.id}~${n.toString(36)}`

/** what the tags of `TAG` say of the text between them */
const TAGS: Record<string, number> = { strong: BOLD, em: ITALIC, del: STRIKE, sup: SUP, sub: SUB }

/** the units of a Markdown text, in the order of the document it opens as */
export function unitsOfSource(md: string): SourceUnits {
  const source = parseSource(md, true)
  let units: SourceUnit[] = []
  let pid = 1
  // (those named by an address are numbered by it, as a document's are; each of the others has a number of its own, as
  // the part that will hold it)
  const pictures: PictureIds = new Map()
  const another = () => numberOf(pictures, `#${pictures.size}`)
  let afterTable = false
  let chain = ''
  // the marks of the file's constructs, the same for every reading of one text: which in order, and how it is written.
  // (Text pasted from another document can then name only a construct that is written as its own was.)
  const marked = new Map<string, Construct>()
  const mark = (c: Construct): string | undefined => {
    // (what the document says by itself needs no mark: a formula, a picture it holds; `<b>…</b>` is its bold)
    if (c.kind === 'math' || (c.kind === 'picture' && /^data:/i.test(c.target ?? '')) || TAG.test(c.lit)) return undefined
    if (!c.id) marked.set((c.id = `${hexOf(hash128(c.lit), 8)}.${marked.size + 1}`), c)
    return c.id
  }
  const notes = source.notes.map((n, k): SourceNote => {
    const lit = `[^${n.label}]`
    const id = `${hexOf(hash128(lit), 8)}.n${k + 1}`
    marked.set(id, { kind: 'footnote', lit, shown: lit, id })
    return { mark: lit, marks: [], id, from: n.lines[0], to: n.lines[1], units: [] }
  })
  let noted = 0
  const marks = (before: string | undefined, c: Construct | undefined) => {
    const id = c && mark(c)
    return id ? (before ? `${before} ${id}` : id) : before
  }
  const lines = (node: object, fallback: [number, number]) => source.at.get(node) ?? fallback

  const add = (u: Unit, from: number, to: number, extra: Partial<SourceUnit> = {}, paras = 1) => {
    // (two tables in a row are kept apart by a paragraph of their own: see the writer of the document)
    if (u.k === 'table' && afterTable) pid++
    afterTable = u.k === 'table'
    units.push({ ...u, q: Math.min(u.q, MAX_QUOTE), from, to, pid, paras, made: [], around: chain, ...extra } as SourceUnit)
    pid += paras
  }

  /** the runs of inline nodes, and what of them is not in them */
  const runsOf = (nodes: Inline[], found: { pic: number; alt: string; src: string }[]): Run[] => {
    const out: Run[] = []
    // the tags still open, by name: where the text of each stands, and the runs after it
    const open: Record<string, number[]> = {}
    const tag = (text: string) => {
      const [, end, name] = /^<(\/?)(\w+)>$/.exec(text)!
      const from = end ? open[name]?.pop() : undefined
      if (!end) (open[name] ??= []).push(out.length)
      // (an end with no start, like a start with no end, stays as typed)
      if (from !== undefined) {
        const bit = TAGS[name]
        // (raised and lowered at once is neither in a document: the inner one of the two holds)
        const not = bit & (SUP | SUB) ? SUP | SUB : 0
        for (let k = from + 1; k < out.length; k++) if (!out[k].math && out[k].pic === undefined && !(out[k].m & not)) out[k].m |= bit
        out[from].t = ''
        return
      }
      out.push({ t: text, m: 0 })
    }
    const walk = (list: Inline[], m: number, href: string | undefined, mk?: string) => {
      for (const n of list) {
        const link = { ...(href ? { href } : {}), ...(mk ? { mk } : {}) }
        const own = (c: Construct | undefined) => {
          const all = marks(mk, c)
          return all ? { mk: all } : {}
        }
        if (n.t === 'text' && n.tag) tag(n.text)
        else if (n.t === 'text') out.push({ t: n.text.replace(/\n/g, ' '), m, ...link, ...own(n.made) })
        else if (n.t === 'br') out.push({ t: '\n', m: 0 })
        else if (n.t === 'code') out.push({ t: n.text, m: m | CODE, ...link })
        else if (n.t === 'math') out.push({ t: '', m: 0, math: { tex: n.tex, delim: n.display ? '$$' : '$' } })
        else if (n.t === 'note') {
          // (in a link it is none of it; however it is written here, it is the same mark)
          const { mark, marks, id } = notes[n.note.number - 1]
          const t = n.made?.lit ?? mark
          marks.push({ t, pid })
          if (n.made) Object.assign(n.made, { lit: mark, shown: mark, id })
          out.push({ t, m, note: n.note.number, mk: noteMark(notes[n.note.number - 1], noted++) })
        } else if (n.t === 'link') {
          const [from, had] = [out.length, n.made?.id]
          walk(n.children, m, href ?? safeHref(n.href), safeHref(n.href) && !href ? marks(mk, n.made) : mk)
          // (around a formula or a footnote's mark only: nothing in the document says that it is a link)
          if (n.made?.id && !had && !out.slice(from).some((r) => r.pic !== undefined || (r.href && r.t.trim()))) {
            marked.delete(n.made.id)
            delete n.made.id
          }
        } else if (n.t === 'image') {
          const alt = cleanAlt(plain(n.children))
          const held = DATA_PICTURE.test(n.src) && !!dataPicture(n.src, 0, 0)
          const pic = held ? another() : numberOf(pictures, cleanAddress(n.src))
          found.push({ pic, alt, src: held ? n.src : cleanAddress(n.src) })
          if (held) {
            out.push({ t: '', m: 0, pic, ...(alt ? { alt } : {}), ...link })
            continue
          }
          // (not in the document, and nothing is fetched: known by its address and alt text)
          if (n.made) n.made.alt = alt
          out.push({ t: '', m: 0, pic, at: cleanAddress(n.src), ...(alt ? { alt } : {}), ...link, ...own(n.made) })
        } else walk(n.children, m | (n.t === 'strong' ? BOLD : n.t === 'em' ? ITALIC : STRIKE), href, mk)
      }
    }
    walk(nodes, 0, undefined)
    return out
  }

  const madeOf = (nodes: Inline[]) => source.constructs.get(nodes) ?? []

  interface Item {
    list: 1 | 2
    num: number
    start: number
    listId: object
    checked?: boolean
  }

  const textUnit = (children: Inline[], h: number, q: number, depth: number, from: number, to: number, item?: Item) => {
    const found: { pic: number; alt: string; src: string }[] = []
    let runs = runsOf(children, found)
    if (item?.checked !== undefined) runs = [{ t: item.checked ? '☑ ' : '☐ ', m: 0 }, ...runs]
    let settled = settle(runs, given(h))
    // (as `unitsOfDoc` has it: an unedited heading is the one the file has)
    const broke = !!h && settled.some((r) => r.t === '\n')
    if (broke) settled = settle(settled.map((r) => (r.t === '\n' ? { ...r, t: ' ', m: 0 } : r)), given(h))
    add(
      { k: 'text', h, q, depth, list: item?.list ?? 0, num: item?.num ?? 0, runs: settled },
      from,
      to,
      { made: madeOf(children), ...(broke ? { broke } : {}), ...(item ? { listId: item.listId, start: item.start } : {}), ...(found.length ? { pictures: found } : {}) },
    )
  }

  const walk = (blocks: Block[], q: number, depth: number, around: [number, number]) => {
    for (const b of blocks) {
      const [from, to] = lines(b, around)
      if (b.t === 'paragraph') textUnit(b.children, 0, q, depth, from, to)
      else if (b.t === 'heading') textUnit(b.children, b.level, q, depth, from, to)
      else if (b.t === 'rule') add({ k: 'rule', q, depth }, from, to)
      else if (b.t === 'code') {
        const lang = FENCE_LANG[b.lang]
        const text = b.text.replace(/\n$/, '')
        const images = lang ? diagrams(lang, text) : null
        if (images)
          for (const image of images) {
            const run: Run = { t: '', m: 0, pic: another(), alt: diagramAlt(lang!, image) }
            add({ k: 'text', q, depth, h: 0, list: 0, num: 0, runs: [run] }, from, to, { image })
          }
        else add({ k: 'code', q, depth, lang: b.lang, text }, from, to)
      } else if (b.t === 'quote') {
        chain += 'q'
        walk(b.children, q + 1, depth, [from, to])
        chain = chain.slice(0, -1)
      } else if (b.t === 'table') {
        const found: { pic: number; alt: string; src: string }[] = []
        const rows = [b.head, ...b.rows].map((r, y) => r.map((c) => settle(runsOf(c, found), y ? 0 : BOLD)))
        const made = [b.head, ...b.rows].flatMap((r) => r.flatMap(madeOf))
        const cells = rows.reduce((n, r) => n + r.length, 0)
        add({ k: 'table', q: 0, depth: 0, align: b.align, rows }, from, to, { made, ...(found.length ? { pictures: found } : {}) }, cells)
      } else {
        const listId = {}
        b.items.forEach((item, n) => {
          const [first, last] = lines(item, [from, to])
          const own: Item = { list: b.ordered ? 2 : 1, num: b.ordered ? b.start + n : 0, start: b.ordered ? b.start : 1, listId, checked: item.checked }
          const [head, ...rest] = item.children
          if (head?.t === 'paragraph') {
            const [a, z] = lines(head, [first, last])
            textUnit(head.children, 0, q, depth + 1, a, z, own)
          } else {
            textUnit([], 0, q, depth + 1, first, first, own)
            if (head && lines(head, [first + 1, last])[0] === first) units[units.length - 1].shares = true
          }
          chain += 'l'
          walk(head?.t === 'paragraph' ? rest : item.children, q, depth + 1, [first, last])
          chain = chain.slice(0, -1)
        })
      }
    }
  }
  walk(source.blocks, 0, 0, [0, source.lines.length - 1])
  const all = units
  source.notes.forEach((n, k) => {
    units = notes[k].units
    pid = 1
    afterTable = false
    walk(n.blocks, 0, 0, n.lines)
  })
  return { units: all, source, marked, notes }
}

function plain(nodes: Inline[]): string {
  return nodes.map((n) => (n.t === 'text' || n.t === 'code' ? n.text : n.t === 'br' ? ' ' : n.t === 'math' ? n.tex : n.t === 'note' ? `[^${n.note.label}]` : plain(n.children))).join('')
}

// ---------------------------------------------------------------- of a document

/** what of a paragraph of the document a file cannot say */
export type Unsaid = 'format' | 'indent' | 'break' | 'cells' | 'picture'

export type DocUnit = Unit & {
  /** the paragraph (or a table's first cell's) it is */
  pid: number
  /** the paragraph it was made from, when it is a new one */
  from?: number
  /** what it has that a file cannot hold */
  extra?: Unsaid[]
  /** the pictures in it, with their addresses */
  pictures?: { pic: number; alt: string; src: string }[]
  /** the footnotes with a mark in it that is text now: of a code block */
  noted?: number[]
}

const MONO = /courier|mono|consolas|menlo|fira code|source code/i

/** what a picture is, however its address is spelled: the bytes of a data: URL, a drawing as the bytes of its text */
export function pictureId(src: string): string {
  if (/^data:/i.test(src)) return src.slice(src.indexOf(',') + 1).replace(/\s+/g, '')
  if (!src.startsWith('<')) return src
  const bytes = new TextEncoder().encode(src)
  let out = ''
  for (let i = 0; i < bytes.length; i += 0x8000) out += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return btoa(out)
}

/** a number for each picture, by what it shows: two texts compare by it */
export type PictureIds = Map<string, number>

export function numberOf(ids: PictureIds, src: string): number {
  const id = pictureId(src)
  let n = ids.get(id)
  if (n === undefined) ids.set(id, (n = ids.size + 1))
  return n
}

interface Shown {
  /** pictures of the document by the part that holds them, as data: URLs */
  images: Map<string, string>
  ids: PictureIds
  /** the footnotes of the file: note `k` of the document is the one at `k - 1` */
  notes: SourceNote[]
  /** how many of their marks were read */
  noted: number
}

/** the runs of a paragraph of the document, and whether they have a look no file holds */
function docRuns(runs: DocInline[], hyper: boolean, shown: Shown, pictures: NonNullable<DocUnit['pictures']>): { runs: Run[]; extra: boolean } {
  const out: Run[] = []
  let extra = false
  for (const r of runs) {
    if (r.tc?.k === 'del') continue
    if (r.t === 'img') {
      // (a picture is what it shows, never the name of its part)
      const src = r.away ?? shown.images.get(r.target) ?? r.target
      const pic = numberOf(shown.ids, src)
      const href = safeHref(r.href)
      pictures.push({ pic, alt: r.alt ?? '', src })
      out.push({ t: '', m: 0, pic, ...(r.away !== undefined ? { at: src } : {}), ...(r.alt ? { alt: r.alt } : {}), ...(href ? { href } : {}), ...(r.mk ? { mk: r.mk } : {}) })
      continue
    }
    if ((r.t !== 'text' && r.t !== 'ref') || r.s.vanish) continue
    if (r.t === 'ref' && r.math) {
      out.push({ t: '', m: 0, math: { tex: r.math.tex, delim: r.math.delim as '$' | '$$' } })
      continue
    }
    if (r.t === 'ref' && r.note?.[0] === 'foot') {
      const note = shown.notes[Number(r.note[1]) - 1]
      if (note) {
        out.push({ t: note.mark, m: (r.s.b ? BOLD : 0) | (r.s.i ? ITALIC : 0) | (r.s.strike || r.s.dstrike ? STRIKE : 0), note: Number(r.note[1]), mk: noteMark(note, shown.noted++) })
        continue
      }
    }
    const s = r.s
    const href = r.t === 'text' ? safeHref(r.href) : undefined
    const m = (s.b ? BOLD : 0) | (s.i ? ITALIC : 0) | (s.strike || s.dstrike ? STRIKE : 0) | (s.font && MONO.test(s.font) ? CODE : 0) | (s.va === 'sup' ? SUP : s.va === 'sub' ? SUB : 0)
    if ((s.hl && s.hl !== 'none') || (hyper && !href && ((s.u && s.u !== 'none') || (s.color && s.color !== 'auto' && s.color !== '#000000')))) extra = true
    out.push({ t: r.text, m, ...(href ? { href } : {}), ...(r.t === 'text' && typeof r.mk === 'string' ? { mk: r.mk } : {}) })
  }
  return { runs: out, extra }
}

/** the units of an edited document; `images`: its pictures by part, `ids`: see PictureIds, `notes`: the footnotes of the file it was opened from */
export function unitsOfDoc(blocks: DocBlock[], images: Map<string, string> = new Map(), ids: PictureIds = new Map(), notes: SourceNote[] = []): DocUnit[] {
  const out: DocUnit[] = []
  const shown: Shown = { images, ids, notes, noted: 0 }
  // how deep the list items open above the next unit go (a table says no depth: one may stand in an item)
  let items = 0
  for (const b of blocks) {
    if (b.t === 'tbl') {
      out.push(tableUnit(b, shown))
    } else if (b.t === 'p') {
      const u = paraUnit(b, shown)
      if (!u || nothing(u)) continue
      if (u.k !== 'table') {
        // (a file says an indent only by the list around: an item is one level under the one above, at most)
        const most = u.k === 'text' && u.list ? items + 1 : items
        if (u.depth > most) {
          u.depth = most
          u.extra = [...(u.extra ?? []), 'indent']
        }
        items = u.depth
      }
      out.push(u)
    }
  }
  asWritten(out, notes)
  return out
}

/** gives each mark in `units` the letters it has in the file, where it is known which one it is: `[^Note]` for the footnote `[^note]` */
function asWritten(units: DocUnit[], notes: SourceNote[]) {
  if (!notes.some((n) => n.marks.some((x) => x.t !== n.mark))) return
  const at = new Map<number, { r: Run; pid: number }[]>()
  for (const u of units)
    for (const r of u.k === 'text' ? u.runs : u.k === 'table' ? u.rows.flat(2) : []) if (r.note) listed(at, r.note, { r, pid: u.pid })
  for (const [note, marks] of at) {
    const all = notes[note - 1].marks
    const pair = (had: { t: string }[], here: { r: Run }[]) => had.length === here.length && here.forEach(({ r }, k) => (r.t = had[k].t))
    // (as many as in the file: they are in its order)
    if (all.length === marks.length) {
      pair(all, marks)
      continue
    }
    if (all.every((x) => x.t === all[0].t)) for (const { r } of marks) r.t = all[0].t
    // (else those before and behind the change, and those of a paragraph that has as many)
    const n = Math.min(all.length, marks.length)
    let k = 0
    for (; k < n && all[k].pid === marks[k].pid; k++) marks[k].r.t = all[k].t
    for (let j = 1; j <= n - k && all[all.length - j].pid === marks[marks.length - j].pid; j++) marks[marks.length - j].r.t = all[all.length - j].t
    const had = new Map<number, typeof all>()
    const here = new Map<number, typeof marks>()
    for (const x of all) listed(had, x.pid, x)
    for (const x of marks) listed(here, x.pid, x)
    for (const [pid, list] of here) pair(had.get(pid) ?? [], list)
  }
}

/** puts `x` in the list at `key` */
function listed<T>(lists: Map<number, T[]>, key: number, x: T) {
  const list = lists.get(key)
  if (list) list.push(x)
  else lists.set(key, [x])
}

function tableUnit(t: Table, shown: Shown): DocUnit {
  const extra = new Set<Unsaid>()
  const pictures: NonNullable<DocUnit['pictures']> = []
  let pid = 0
  const align: string[] = []
  const rows = t.rows.map((r, y) =>
    r.cells.flatMap((c, x) => {
      if (c.colSpan > 1 || c.rowSpan !== 1) extra.add('cells')
      const paras = c.blocks.filter((p): p is Paragraph => p.t === 'p')
      pid ||= paras[0]?.pid ?? 0
      const a = paras[0]?.ps.align
      align[x] ||= a === 'left' || a === 'center' || a === 'right' ? a : ''
      // (the lines of a cell are one in a file)
      const runs = paras.flatMap((p, k) => {
        const { runs: read, extra: look } = docRuns(p.runs, false, shown, pictures)
        // (a color, a font: as of a paragraph outside a table)
        if (look) extra.add('format')
        if ((k && read.length) || read.some((run) => run.t.includes('\n'))) extra.add('break')
        return [...(k ? [{ t: ' ', m: 0 } as Run] : []), ...read.map((run) => (run.math || run.pic !== undefined ? run : { ...run, t: run.t.replace(/\n/g, ' ') }))]
      })
      return [settle(runs, y ? 0 : BOLD), ...Array.from({ length: c.colSpan - 1 }, () => [] as Run[])]
    }),
  )
  return { k: 'table', q: 0, depth: 0, align, rows, pid, ...(extra.size ? { extra: [...extra] } : {}), ...(pictures.length ? { pictures } : {}) }
}

/** points between a quote's bar and its text, before the quote's depth: see the writer of the document */
export const QUOTE_SPACE = 6

function paraUnit(p: Paragraph, shown: Shown): DocUnit | null {
  const space = p.ps.bLeft?.space
  const q = space === undefined ? 0 : Math.max(0, Math.round(space) - QUOTE_SPACE)
  const list = p.lst === 'number' ? 2 : p.lst === 'bullet' ? 1 : 0
  const depth = list ? (p.ilvl ?? 0) + 1 : Math.max(0, Math.round(((p.ps.indL ?? 0) - q * 18) / 36))
  const base = { q, depth, pid: p.pid ?? 0, ...(p.from !== undefined && p.from !== p.pid ? { from: p.from } : {}) }
  if (p.code !== undefined) {
    const noted: number[] = []
    let left = false
    // (it holds text only: a formula, a footnote's mark and a picture by its address are there as they are written)
    const text = p.runs.map((r) => {
      if (r.t === 'img' && r.tc?.k !== 'del') {
        left ||= r.away === undefined
        return r.away === undefined ? '' : `![${r.alt ?? ''}](${r.away})`
      }
      if ((r.t !== 'text' && r.t !== 'ref') || r.s.vanish || r.tc?.k === 'del') return ''
      if (r.t === 'text') return r.text
      if (r.math) return r.math.delim + r.math.tex + r.math.delim
      const note = r.note?.[0] === 'foot' ? shown.notes[Number(r.note[1]) - 1] : undefined
      if (!note) return ''
      noted.push(Number(r.note![1]))
      return note.mark
    }).join('')
    return { ...base, k: 'code', lang: p.code, text, ...(noted.length ? { noted } : {}), ...(left ? { extra: ['picture'] } : {}) }
  }
  const h = p.ps.outline !== undefined && p.ps.outline < 6 ? p.ps.outline + 1 : 0
  const pictures: NonNullable<DocUnit['pictures']> = []
  const read = docRuns(p.runs, !h, shown, pictures)
  let runs = settle(read.runs, given(h))
  const extra: Unsaid[] = []
  if (h && runs.some((r) => r.t === '\n')) {
    extra.push('break')
    runs = settle(runs.map((r) => (r.t === '\n' ? { t: ' ', m: 0 } : r)), given(h))
  }
  if (read.extra || (p.ps.align !== undefined && p.ps.align !== 'left' && !(runs.length === 1 && runs[0].pic !== undefined))) extra.push('format')
  if (!runs.length && !list && !h && p.ps.bBottom) return { ...base, k: 'rule' }
  return { ...base, ...(extra.length ? { extra } : {}), ...(pictures.length ? { pictures } : {}), k: 'text', h, list: h ? 0 : list, num: list === 2 ? (p.marker?.num?.n ?? 1) : 0, runs }
}

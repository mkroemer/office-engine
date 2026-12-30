/**
 * The structure of a document's pages, for a tagged PDF (#335): the layout names on every drawing command the node whose
 * content it is, as it draws. The nodes stand in the order the blocks are first drawn, which is the document's; what a
 * page end cuts, and what goes on in the next column, is one node all the same. What a block is comes from
 * `../structure.ts`, the rule the view and the web page go by.
 */
import { rectPath } from '../../draw/path'
import type { DrawItem, TagNode } from '../../draw/types'
import { headerRows, headingLevel, listItem } from '../structure'
import type { Paragraph, Table, TableCell } from '../types'

/** a paragraph's nodes: its text's, its list marker's, and the link or language its last part drawn was in */
export interface ParaTags {
  body: TagNode
  label?: TagNode
  link?: { href: string; node: TagNode }
  span?: { lang: string; node: TagNode }
}

/** what of a segment of a line says which node it is content of */
export interface Tagged {
  k: 'text' | 'obj'
  marker?: boolean
  href?: string
  lang?: string
  /** a picture or chart, with its description */
  figure?: { alt?: string }
}

/** where a picture stands on its page: x, y, width, height */
export type Box = [number, number, number, number]

/** nothing of these is seen: a picture that could not be drawn gives no command, or empty groups */
const nothing = (items: DrawItem[], from: number): boolean => {
  for (let i = from; i < items.length; i++) {
    const it = items[i]
    if (it.t !== 'link' && !(it.t === 'group' && nothing(it.items, 0))) return false
  }
  return true
}

/** content for a figure that shows nothing, so that its description is in the file: its box, with nothing drawn */
function keep(node: TagNode, items: DrawItem[], from: number, box: Box) {
  if (node.alt && nothing(items, from)) items.push({ t: 'group', clip: rectPath(...box), items: [], tag: node })
}

/** a list open in a scope: its node, the last item's body (where a list below it goes) */
interface OpenList {
  level: number
  list: string
  bullet: boolean
  node: TagNode
  body?: TagNode
}

function child(into: TagNode, role: string): TagNode {
  const node: TagNode = { role, in: into }
  ;(into.kids ??= []).push(node)
  return node
}

export class Tagger {
  readonly root: TagNode = { role: 'Document' }
  private paras = new WeakMap<Paragraph, ParaTags>()
  private cells = new WeakMap<TableCell, TagNode>()
  private tables = new WeakSet<Table>()
  private notes = new Map<string, TagNode>()
  private lists = new WeakMap<TagNode, OpenList[]>()

  /** the nodes of `p`, a block of `scope` (the document, a cell, a note): made when it is first drawn */
  para(p: Paragraph, scope: TagNode): ParaTags {
    let tags = this.paras.get(p)
    if (tags) return tags
    const heading = headingLevel(p)
    const item = heading ? null : listItem(p)
    let open = this.lists.get(scope)
    if (!item) {
      if (open) open.length = 0
      tags = { body: child(scope, heading ? `H${Math.min(6, heading)}` : 'P') }
    } else {
      if (!open) this.lists.set(scope, (open = []))
      // (nine levels, as Word has: a file cannot nest the tree without end)
      const level = Math.min(9, item.depth + 1)
      const list = p.marker!.list ?? ''
      while (open.length && open[open.length - 1].level > level) open.pop()
      let top = open[open.length - 1]
      if (top?.level === level && (top.list !== list || top.bullet !== item.bullet)) {
        open.pop()
        top = open[open.length - 1]
      }
      if (top?.level !== level) open.push((top = { level, list, bullet: item.bullet, node: child(top?.body ?? scope, 'L') }))
      const li = child(top.node, 'LI')
      const label = child(li, 'Lbl')
      top.body = child(li, 'LBody')
      tags = { body: child(top.body, 'P'), label }
    }
    this.paras.set(p, tags)
    return tags
  }

  /** the node of a cell of `t`, a block of `scope`: the whole table's nodes are made with its first cell drawn */
  cell(t: Table, cell: TableCell, scope: TagNode): TagNode | undefined {
    if (!this.tables.has(t)) {
      this.tables.add(t)
      const open = this.lists.get(scope)
      if (open) open.length = 0
      const table = child(scope, 'Table')
      const head = headerRows(t.rows)
      t.rows.forEach((row, ri) => {
        const tr = child(table, 'TR')
        for (const c of row.cells) {
          const node = child(tr, ri < head ? 'TH' : 'TD')
          if (c.colSpan > 1 || c.rowSpan > 1) node.span = [Math.max(1, c.colSpan), Math.max(1, c.rowSpan)]
          this.cells.set(c, node)
        }
      })
    }
    return this.cells.get(cell)
  }

  /** a footnote's node, where it is first called */
  note(key: string): TagNode {
    let node = this.notes.get(key)
    if (!node) this.notes.set(key, (node = child(this.root, 'Note')))
    return node
  }

  /** names on items[from..], the drawing of one segment of a line of a paragraph, the node they are content of */
  static mark(tags: ParaTags, items: DrawItem[], from: number, seg: Tagged, box?: Box) {
    if (from >= items.length && !seg.figure?.alt) return
    let node = seg.marker && tags.label ? tags.label : tags.body
    if (seg.href) {
      if (tags.link?.href !== seg.href) tags.link = { href: seg.href, node: { role: 'Link', in: node, inline: true } }
      node = tags.link.node
      tags.span = undefined
    } else {
      tags.link = undefined
      if (seg.lang) {
        if (tags.span?.lang !== seg.lang) tags.span = { lang: seg.lang, node: { role: 'Span', in: node, inline: true, lang: seg.lang } }
        node = tags.span.node
      } else tags.span = undefined
    }
    if (seg.figure) node = { role: 'Figure', in: node, inline: true, ...(seg.figure.alt ? { alt: seg.figure.alt } : {}) }
    for (let i = from; i < items.length; i++) {
      const it = items[i]
      // (lines under, through and behind text are decoration; a link over a picture is the link's, not the picture's)
      if (it.t === 'link') it.tag = seg.figure ? node.in : node
      else if (it.t !== 'path') it.tag = node
    }
    if (seg.figure && box) keep(node, items, from, box)
  }

  /** the drawing of a floating object of a paragraph: a picture, or a text box read with its paragraph */
  static float(tags: ParaTags, items: DrawItem[], figure: { alt?: string } | undefined, box: Box) {
    const node: TagNode = figure ? { role: 'Figure', in: tags.body, inline: true, ...(figure.alt ? { alt: figure.alt } : {}) } : tags.body
    for (const it of items) if (it.t !== 'path') it.tag = node
    if (figure) keep(node, items, 0, box)
  }
}

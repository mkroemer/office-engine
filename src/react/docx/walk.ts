/**
 * The places a document has text: the body (table cells at any depth, text boxes on runs; a content control's
 * paragraphs are read as those around them), the headers and footers of its sections, footnotes and endnotes. Find,
 * the list of comments and the downloads ask here, so that none of them has a list of its own that leaves one out.
 */
import type { Block, DocxMeta, Inline, Paragraph } from '../../core/docx/types'
import { isHidden } from '../../core/docx/table-look'
import { viewSections } from './paginate'

/** a text of the document besides its body: a header or footer part, a footnote or an endnote */
export interface Story {
  kind: 'header' | 'footer' | 'footnote' | 'endnote'
  blocks: Block[]
  /** of a note: its w:id */
  id?: string
}

/** where a paragraph of a story stands */
export interface Spot {
  /** the block of the story it is in */
  bi: number
  /** `bi`, or in a table `bi.row`: what says which page shows it */
  at: string
  /** its address, when it is a paragraph of the story or of a cell of one of its tables: what the editor edits, of the body */
  pa?: string
  /** it is in a text box, anchored at this offset of the paragraph at `at` */
  box?: number
  /** it is in a hidden row of a table: on no page */
  hidden?: boolean
}

/**
 * Each paragraph of `blocks`, in reading order: those of a table cell by cell (of tables in them too), those of a text
 * box after the paragraph it is anchored to. `skip`: a box that is not gone into.
 */
export function eachParagraph(blocks: Block[], see: (p: Paragraph, spot: Spot) => void, skip?: (box: Inline) => boolean): void {
  const paragraph = (p: Paragraph, spot: Spot) => {
    see(p, spot)
    let o = 0
    for (const r of p.runs) {
      if (r.t === 'box' && !skip?.(r)) for (const b of r.blocks) inner(b, { ...spot, pa: undefined, box: spot.box ?? o })
      o += r.t === 'text' ? r.text.length : 1
    }
  }
  /** a block inside a text box or a cell of a cell: it has no address of its own */
  const inner = (b: Block, spot: Spot) => {
    if (b.t === 'p') paragraph(b, spot)
    else if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) for (const x of c.blocks) inner(x, isHidden(r) ? { ...spot, hidden: true } : spot)
  }
  blocks.forEach((b, bi) => {
    if (b.t === 'p') paragraph(b, { bi, at: String(bi), pa: String(bi) })
    else if (b.t === 'tbl')
      b.rows.forEach((r, ri) =>
        r.cells.forEach((c, ci) =>
          c.blocks.forEach((x, pi) => {
            const at = `${bi}.${ri}`
            const row = isHidden(r) ? { bi, at, hidden: true } : { bi, at }
            if (x.t === 'p') paragraph(x, { ...row, pa: `${at}.${ci}.${pi}` })
            else inner(x, row)
          }),
        ),
      )
  })
}

/**
 * The header and footer parts the sections of the document name, once each, the headers first. `shown`: without those
 * no page can show (a first page's without "different first page", an even page's without different odd and even ones).
 */
export function headerFooters(blocks: Block[], meta: DocxMeta | null, shown = false): Story[] {
  if (!meta?.parts?.size) return []
  const secs = viewSections(blocks, meta)
  const out: Story[] = []
  const had = new Set<Block[]>()
  for (const kind of ['header', 'footer'] as const) {
    const Kind = kind === 'header' ? 'Header' : 'Footer'
    for (const s of secs)
      for (const key of [`first${Kind}`, kind, `even${Kind}`] as const) {
        if (shown && ((key.startsWith('first') && !s.sx?.titlePg) || (key.startsWith('even') && !meta.evenOdd))) continue
        const part = meta.parts.get(s.hf[key] ?? '')
        if (part && !had.has(part)) {
          had.add(part)
          out.push({ kind, blocks: part })
        }
      }
  }
  return out
}

const keys = new WeakMap<object, string>()
let keyed = 0
/** what the view names a paragraph by that has no address (`data-at`), for as long as the paragraph is the same */
export function drawnKey(of: Paragraph | Block[]): string {
  let k = keys.get(of)
  if (k === undefined) keys.set(of, (k = String(++keyed)))
  return k
}

/** `copy`, shown in the place of `of`, is found by its name */
export const drawnAs = (copy: Paragraph, of: Paragraph) => void keys.set(copy, drawnKey(of))

/** the footnotes and endnotes as the worker reads them (`docx.notes`) */
export interface Notes {
  foot: Map<string, Block[]>
  end: Map<string, Block[]>
}

export const noteStories = (notes: Notes): Story[] => [
  ...[...notes.foot].map(([id, blocks]): Story => ({ kind: 'footnote', blocks, id })),
  ...[...notes.end].map(([id, blocks]): Story => ({ kind: 'endnote', blocks, id })),
]

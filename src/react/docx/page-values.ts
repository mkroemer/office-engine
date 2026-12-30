/**
 * Headers and footers as a page of the view shows them: the fields only the pages know (`core/docx/page-values.ts`)
 * worked out for it. The body keeps the stored results on screen, where offsets in its text are what is edited.
 */
import { eachStyled, mapParagraphs, pageObjects, pageValue, type PageAt, type StyledPages } from '../../core/docx/page-values'
import { noteNumbers, numbered, type NoteNumbers } from '../../core/docx/note-numbers'
import type { Block, DocxMeta, Paragraph, SectExtra } from '../../core/docx/types'
import { pageAt, pagesOf, pieceOf, type Lines, type PageSlice } from './paginate'
import { drawnAs } from './walk'

/** the page that row of the table at block `bi` begins on; -1: it is on none yet */
function rowPage(pages: PageSlice[], bi: number, row: number): number {
  let [page, last] = pagesOf(pages, bi)
  while (page >= 0 && page < last && row >= (pieceOf(pages[page], bi).to ?? Infinity)) page++
  return page
}

/**
 * The page offset `o` of block `cp` of cell `ci`, row `ri`, of the table at block `bi` is on (of a nested table, `o` is
 * its row): a row the page end cuts goes on on the next one. -1: the table is on none yet.
 */
export function cellPage(pages: PageSlice[], bi: number, ri: number, ci: number, cp: number, o: number, table: Block, lines: Lines | undefined): number {
  const [first, last] = pagesOf(pages, bi)
  const nested = table.t === 'tbl' && table.rows[ri]?.cells[ci]?.blocks[cp]?.t === 'tbl'
  for (let pi = last; pi > first; pi--) {
    const { from, fromRow } = pieceOf(pages[pi], bi)
    if (ri < from) continue
    const cur = ri === from ? fromRow?.cur[ci] : undefined
    // (where a line starts that is not read yet: the start of the paragraph is above it)
    if (!cur || cp > cur.b || (cp === cur.b && o >= (cur.l ? (nested ? cur.l : (lines?.rows?.[ri]?.cells[ci]?.blocks[cp]?.at?.[cur.l] ?? (o ? 0 : Infinity))) : 0))) return pi
  }
  return first
}

/** whether `p` is block `b`, or in it: a cell of a table, a text box */
const holds = (b: Block, p: Paragraph, depth = 0): boolean =>
  b === p ||
  (depth < 12 &&
    (b.t === 'p'
      ? b.runs.some((r) => r.t === 'box' && r.blocks.some((x) => holds(x, p, depth + 1)))
      : b.t === 'tbl' && b.rows.some((r) => r.cells.some((c) => c.blocks.some((x) => holds(x, p, depth + 1))))))

/** `cellPage` for offset `o` of paragraph `p`, which is somewhere in row `ri` of `table` */
function pageInRow(pages: PageSlice[], bi: number, ri: number, p: Paragraph, o: number, table: Block, lines: Lines | undefined): number {
  const [first, last] = pagesOf(pages, bi)
  // (a row on one page only: no need to look for the paragraph)
  if (first === last || table.t !== 'tbl') return first
  if (!pages.slice(first + 1, last + 1).some((page) => pieceOf(page, bi).fromRow && pieceOf(page, bi).from === ri)) return rowPage(pages, bi, ri)
  for (const [ci, c] of table.rows[ri].cells.entries()) {
    const cp = c.blocks.findIndex((x) => holds(x, p))
    if (cp < 0) continue
    const b = c.blocks[cp]
    const at = b.t === 'tbl' ? b.rows.findIndex((r) => r.cells.some((x) => x.blocks.some((y) => holds(y, p)))) : b === p ? o : 0
    return cellPage(pages, bi, ri, ci, cp, at, table, lines)
  }
  return rowPage(pages, bi, ri)
}

/** the numbers the notes show on the pages laid out (see `noteNumbers`); pages count from 0 */
export function notesOnPages(blocks: Block[], sections: readonly { end: number; sx?: SectExtra }[], settings: DocxMeta['notePr'], pages: PageSlice[], lines: WeakMap<Block, Lines>): NoteNumbers | undefined {
  return noteNumbers(blocks, sections, settings, (_key, bi, row, p, offset) => {
    const b = blocks[bi]
    // (a reference in a text box stands where the paragraph around it does)
    const page = b.t === 'tbl' ? pageInRow(pages, bi, row, p, offset, b, lines.get(b)) : b === p ? pageAt(pages, bi, offset, lines.get(b)) : pagesOf(pages, bi)[0]
    return page < 0 ? undefined : page
  })
}

/** block `b` of the body as the page shows it: with the notes' numbers */
export const numberedBlock = (b: Block, n: NoteNumbers): Block => numbered([b], n, { copied: drawnAs })[0]

/** where the paragraphs of the styles `wanted` begin, on the pages laid out */
export function styledOnPages(blocks: Block[], wanted: ReadonlySet<string>, pages: PageSlice[], lines: WeakMap<Block, Lines>): StyledPages {
  const out: StyledPages = new Map()
  if (!wanted.size) return out
  eachStyled(blocks, wanted, (id, s, bi, row, p) => {
    const b = blocks[bi]
    const page = b.t === 'tbl' ? pageInRow(pages, bi, row, p, 0, b, lines.get(b)) : pagesOf(pages, bi)[0]
    if (page < 0) return
    let list = out.get(id)
    if (!list) out.set(id, (list = []))
    list.push({ page, s })
  })
  return out
}

/**
 * A header or footer part with its page fields as `at` has them, the same list where it has none. Each is one object,
 * for the finder too (no `at`: the stored results), which so finds nothing in what another page shows otherwise.
 */
export function pageBlocks(part: Block[], at?: PageAt): Block[] {
  return mapParagraphs(part, (p, was) => {
    const now = pageObjects(p, (code) => at && pageValue(code, at))
    if (now !== was) drawnAs(now, was)
    return now
  })
}

/**
 * The text of a PDF file's pages, and what Ctrl/⌘+C copies of them. Only the pages near the view are in the DOM, and
 * nothing stands between their text layers: the browser's own copy would leave pages out and join the last line of one
 * to the next. So a copy of all pages, or of a selection over more than one, is put together here.
 */
import type { PDFDocumentProxy, PDFPageProxy } from 'pdfjs-dist'
import { getSel } from '../common/dom'

/** the text of a page as lines */
async function pageText(page: PDFPageProxy): Promise<string> {
  const tc = await page.getTextContent()
  let s = ''
  for (const it of tc.items) if ('str' in it) s += it.str + (it.hasEOL ? '\n' : '')
  return s.trimEnd()
}

/** the text of the pages, each read once; `known` once it has been */
export class PageTexts {
  private read = new Map<number, Promise<string>>()
  private had = new Map<number, string>()

  constructor(private doc: PDFDocumentProxy) {}

  get(i: number): Promise<string> {
    let p = this.read.get(i)
    if (!p) {
      p = this.doc.getPage(i + 1).then(pageText)
      this.read.set(i, p)
      p.then(
        (s) => this.had.set(i, s),
        () => this.read.delete(i),
      )
    }
    return p
  }

  known = (i: number): string | undefined => this.had.get(i)

  /** pages `from` to before `to`, one after the other: the page stays usable while thousands are read */
  async range(from: number, to: number): Promise<string[]> {
    const out: string[] = []
    for (let i = from; i < to; i++) out.push(this.known(i) ?? (await this.get(i)))
    return out
  }
}

/** between two pages: an empty line, as in the File menu's plain text */
export const BETWEEN_PAGES = '\n\n'

/** the selection's range, also for one inside a shadow root (where the document only names its host) */
export function selectedRange(el: Element): Range | null {
  const sel = getSel(el)
  return sel?.rangeCount ? sel.getRangeAt(0) : null
}

/** what of a text layer is inside `range`, its line ends kept */
function selectedOf(layer: Element, range: StaticRange): string {
  const r = layer.ownerDocument.createRange()
  r.selectNodeContents(layer)
  // where an end of the range is: before the layer's text (-1), in it (0), after it (1): a page's box holds more
  const start = r.comparePoint(range.startContainer, range.startOffset)
  const end = r.comparePoint(range.endContainer, range.endOffset)
  if (start > 0 || end < 0) return ''
  if (start === 0) r.setStart(range.startContainer, range.startOffset)
  if (end === 0) r.setEnd(range.endContainer, range.endOffset)
  let out = ''
  const walk = (n: Node) => {
    if (n.nodeType === Node.TEXT_NODE) out += n.textContent
    else if (n.nodeName === 'BR') out += '\n'
    else n.childNodes.forEach(walk)
  }
  walk(r.cloneContents())
  return out.replace(/^\n+|\n+$/g, '')
}

export interface PagesCopy {
  /** the pages whose text is read for it: from `from` to before `to` */
  from: number
  to: number
  /** the text, once theirs is */
  join: (between: string[]) => string
}

/**
 * The page an end of a selection is in; `whole` when it is the box of all pages that holds the end, between two of
 * them: the page after a start, the page before an end, is then selected as a whole.
 */
export function endPage(pages: Element, node: Node, offset: number, end: boolean): { box: HTMLElement; whole: boolean } | null {
  if (node === pages) {
    const box = pages.children[end ? offset - 1 : offset] as HTMLElement | undefined
    return box?.classList.contains('de-pdf-page') ? { box, whole: true } : null
  }
  const box = (node.nodeType === Node.ELEMENT_NODE ? (node as Element) : node.parentElement)?.closest<HTMLElement>('.de-pdf-page')
  return box && pages.contains(box) ? { box, whole: false } : null
}

/**
 * What a copy of `range` takes, when it is more than the browser can copy by itself: the pages from one to another,
 * the first and last as far as they are selected (from the DOM: they stay in it, see `PdfPages`), those between as
 * a whole. Null when the selection is within one page, or not of these pages alone.
 *
 * The box of the pages in the DOM begins and ends with a node of its own (see `PdfPages`): an end of the selection in
 * one of them, or before or after all of the box, is at the start or the end of the file of `count` pages, whichever
 * of them are in the DOM. "Select all" puts the ends there, and there they stay while the reader moves the other.
 */
export function selectionCopy(pages: Element, range: StaticRange, count: number): PagesCopy | null {
  /** an end: its page, and the page's box while only a part of it is selected */
  const at = (node: Node, offset: number, end: boolean) => {
    const edge = end ? pages.lastElementChild : pages.firstElementChild
    if (edge?.contains(node) || (node === pages && offset === (end ? pages.childNodes.length : 0))) return { i: end ? count - 1 : 0, box: null }
    const p = endPage(pages, node, offset, end)
    return p && { i: Number(p.box.dataset.page) - 1, box: p.whole ? null : p.box }
  }
  const first = at(range.startContainer, range.startOffset, false)
  const last = at(range.endContainer, range.endOffset, true)
  if (!first || !last || first.i > last.i || (first.box && last.box && first.i === last.i)) return null
  const part = (box: HTMLElement | null) => {
    const layer = box?.querySelector('.textLayer')
    return layer ? selectedOf(layer, range) : ''
  }
  const head = part(first.box)
  const tail = part(last.box)
  return {
    from: first.box ? first.i + 1 : first.i,
    to: last.box ? last.i : last.i + 1,
    join: (between) => [...(head ? [head] : []), ...between, ...(tail ? [tail] : [])].join(BETWEEN_PAGES),
  }
}

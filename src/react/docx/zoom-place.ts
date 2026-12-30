/**
 * The place that stays where it is on screen when the zoom changes: a point of the drawn pages, by the paragraph (else
 * the page) it is in and how far into it.
 */
import type { Block } from '../../core/docx/types'

export interface ZoomPlace {
  /** the paragraph, by its block, the rest of its address and the character its part on the page starts at; none: the point is beside the text */
  b?: Block
  sub: string
  from?: string
  /** the page, from 1, and how far down it the point is (0…1), with what is left over beside it (px: the gap between pages does not zoom) */
  page: number
  down: number
  over: number
  /** how far into the paragraph, or the page, the point is (0…1), and how far beside it (px) */
  fx: number
  fy: number
  left: number
  /** where in the box it is, from its top left corner */
  dx: number
  dy: number
  /** the side its lines start at, when that was in view: it stays in view too, or a page grown wider than the view shows no line from its start */
  start?: 'left' | 'right'
  /** what it was taken for (see `DocxView`), and where the box was scrolled to once it was put back, down and across */
  of: string
  y?: number
  x?: number
  tries: number
}

/** renders a place is looked for in, at most: one never drawn is given up, and does not scroll the view later on */
export const TRIES = 12

/** whether the box was scrolled since the place was put back; `y`: where it is now. (Across, a page that got narrower takes the view along: no reader did) */
export function scrolledFrom(p: ZoomPlace, sc: HTMLElement, y: number): boolean {
  if (p.y === undefined || p.x === undefined) return false
  const most = Math.max(0, sc.scrollWidth - sc.clientWidth)
  return Math.abs(y - p.y) > 1 || Math.abs(sc.scrollLeft - Math.min(most, Math.max(-most, p.x))) > 1
}

const at = (v: number, from: number, size: number) => (size > 0 ? Math.min(1, Math.max(0, (v - from) / size)) : 0)

/** from the start of a line to the side of the view, at least (px) */
const START = 24

/** the place at the point (x, y) of the window; undefined when no page is drawn. `lines`: the start of its lines stays in view */
export function placeAt(root: HTMLElement, sc: HTMLElement, blocks: Block[], x: number, y: number, of: string, lines: boolean): ZoomPlace | undefined {
  const box = sc.getBoundingClientRect()
  let page: HTMLElement | undefined
  let pr: DOMRect | undefined
  let far = Infinity
  for (const el of root.querySelectorAll<HTMLElement>(':scope > .de-page')) {
    const r = el.getBoundingClientRect()
    const d = Math.max(r.top - y, y - r.bottom, 0)
    if (d < far) [page, pr, far] = [el, r, d]
  }
  if (!page || !pr) return
  // (the innermost paragraph there: a cell's, not its table; of two columns the one under the point)
  let el: HTMLElement | undefined
  let r: DOMRect | undefined
  let beside = Infinity
  for (const p of page.querySelectorAll<HTMLElement>('[data-pa]')) {
    const b = p.getBoundingClientRect()
    if (b.top > y || b.bottom < y || p.closest('.de-head-copy')) continue
    const d = Math.max(b.left - x, x - b.right, 0)
    if (d <= beside) [el, r, beside] = [p, b, d]
  }
  const pa = el?.dataset.pa ?? ''
  const bi = parseInt(pa, 10)
  const own = r ?? pr
  const fx = at(x, own.left, own.width)
  const start = el && getComputedStyle(el).direction === 'rtl' ? 'right' : 'left'
  return {
    b: el && blocks[bi],
    sub: pa.slice(String(bi).length),
    from: el?.dataset.from,
    page: Number(page.dataset.page),
    down: at(y, pr.top, pr.height),
    over: Math.min(0, y - pr.top) + Math.max(0, y - pr.bottom),
    fx,
    fy: at(y, own.top, own.height),
    left: x - own.left - fx * own.width,
    dx: x - box.left,
    dy: y - box.top,
    start: lines && own[start] >= box.left && own[start] <= box.right ? start : undefined,
    of,
    tries: 0,
  }
}

/** how far the place is from where it was in the box, as drawn now (px the box scrolls by); undefined when it is not drawn */
export function movedBy(root: HTMLElement, sc: HTMLElement, blocks: Block[], p: ZoomPlace): { x: number; y: number } | undefined {
  const page = `.de-page[data-page="${p.page}"]`
  const bi = p.b ? blocks.indexOf(p.b) : -1
  const parts = bi < 0 ? [] : [...root.querySelectorAll<HTMLElement>(`[data-pa="${bi}${p.sub}"]`)].filter((e) => !e.closest('.de-head-copy'))
  const el = bi < 0 ? root.querySelector<HTMLElement>(page) : (parts.find((e) => e.dataset.from === p.from) ?? parts[0])
  if (!el) return
  const r = el.getBoundingClientRect()
  const box = sc.getBoundingClientRect()
  const k = (sc.offsetHeight && box.height / sc.offsetHeight) || 1
  let x = r.left + p.fx * r.width + p.left - box.left - p.dx
  if (p.start === 'left') x = Math.min(x, r.left - box.left - START)
  else if (p.start) x = Math.max(x, r.right - box.left - sc.clientWidth * k + START)
  // (in a box the host shows scaled a pixel scrolled is not one on screen)
  return { x: x / k, y: (r.top + p.fy * r.height + (bi < 0 ? p.over : 0) - box.top - p.dy) / k }
}

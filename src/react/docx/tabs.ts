/**
 * Tab stops. The browser lays the text out and only knows tabs every so many spaces from where the text of the
 * paragraph starts: that is where a tab of a Word document goes when the paragraph sets no stop and is not indented
 * (the document's default tab stop is its tab size). Else (the paragraph sets its own stops, holds an absolute position
 * tab, is indented: the default stops count from the text margin, and a hanging indent is a stop; or a tab has a line
 * under or through it, which a browser does not draw under a tab) each of its tabs is an element of no width of its
 * own, with the gap that brings the text after it to the stop before it: to the left of it, centered on it, ending at
 * it, or with its decimal symbol on it. Text at such a stop past the edge of the paragraph stays on its line, as in Word
 * (a page number at the margin, in a contents line whose text ends before it). Done on the elements as they are drawn (and as they are measured), again
 * after every change. A slide's paragraphs with tabs are laid out the same way.
 */
import { createElement, type ReactNode } from 'react'
import { decimalAt } from '../../core/decimal'
import type { ParaStyle } from '../../core/docx/types'

const PX = 96 / 72

type AbsTab = { a: string; indent?: boolean; ld?: string }

/**
 * Text with each of its tabs an element of its own, given its width by `layoutTabs`. An absolute position tab says
 * where it goes: `ptab` is the first tab's, `tabs` each one's when there are several (null: a tab to the next stop).
 * `apart`: the text between them is in elements too.
 */
export function tabPieces(text: string, ptab?: AbsTab, tabs?: (AbsTab | null)[], apart = false): ReactNode {
  if (!text.includes('\t')) return text
  const out: ReactNode[] = []
  text.split('\t').forEach((part, i) => {
    if (i > 0) {
      const abs = tabs ? tabs[i - 1] : i === 1 ? ptab : undefined
      out.push(createElement('span', { key: i, className: 'de-tabchar', 'data-ptab': abs?.a, 'data-rel': abs?.indent ? 'indent' : undefined, 'data-ld': abs?.ld }, '\t'))
    }
    if (part) out.push(apart ? createElement('span', { key: `t${i}` }, part) : part)
  })
  return out
}
/** where a tab goes without a stop set, in a document that does not say: the next half inch */
const DEFAULT_STOP = 36 * PX

/** px of a line given to what stands after a tab while it is measured: more than any page is wide */
const ROOM = 3000

/** the default tab stop of the document: the tab size of its paragraphs (a length) */
const defaultStop = (size: string | undefined) => (/px$/.test(size ?? '') && parseFloat(size!) >= 1 ? parseFloat(size!) : DEFAULT_STOP)

interface Stop {
  /** px from the text margin */
  pos: number
  a: string
  ld?: string
}

/** `data-tabs` of a paragraph element: "pos,a,ld;…" (pt), empty when it only holds absolute position tabs */
export function tabsAttr(tabs: { pos: number; a: string; ld?: string }[] | undefined): string {
  return (tabs ?? []).map((t) => `${+t.pos.toFixed(2)},${t.a}${t.ld ? ',' + t.ld : ''}`).join(';')
}

function stopsOf(attr: string): Stop[] {
  const out: Stop[] = []
  for (const part of attr.split(';')) {
    const [pos, a, ld] = part.split(',')
    if (a && Number.isFinite(Number(pos))) out.push({ pos: Number(pos) * PX, a, ld })
  }
  return out
}

/**
 * The width, on its first line, of what stands between the tab `from` and the tab `to` (the end of the paragraph
 * without one), px on screen; `upTo`: of so many characters of it (below 0: all). Read text by text: a range over the
 * elements between the two is not read the same by every browser.
 */
function widthBetween(pel: HTMLElement, from: HTMLElement, to: HTMLElement | undefined, upTo = -1): number {
  const doc = pel.ownerDocument
  const range = doc.createRange()
  const walker = doc.createTreeWalker(pel, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  let top: number | undefined
  let a = Infinity
  let b = -Infinity
  const add = (rects: Iterable<DOMRect>) => {
    for (const r of rects) {
      if (!r.width) continue
      top ??= r.top
      // (what goes on on the next line is not what stands at the stop)
      if (Math.abs(r.top - top) > r.height / 2) continue
      a = Math.min(a, r.left)
      b = Math.max(b, r.right)
    }
  }
  let started = false
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (n === from) started = true
    if (n === to) break
    if (!started || from.contains(n)) continue
    if (n.nodeType === 1) {
      // a picture, an equation, a drawing: its box, not what is in it (a cut picture holds a larger one)
      const e = n as Element
      const whole = e.matches('img, math, svg, .de-pic, .de-ddgm, .de-rule, .de-tbox')
      // (what floats over the page takes no width)
      if (whole && !e.matches('.de-float')) add([e.getBoundingClientRect()])
      if (whole) walker.currentNode = lastIn(e)
      continue
    }
    const len = n.textContent?.length ?? 0
    range.setStart(n, 0)
    range.setEnd(n, upTo < 0 ? len : Math.min(upTo, len))
    add(range.getClientRects())
    if (upTo >= 0 && (upTo -= len) < 0) break
  }
  return b > a ? b - a : 0
}

/** the last node of `n`'s content, `n` itself where it has none: where a walk goes on to pass it over */
const lastIn = (n: Node): Node => (n.lastChild ? lastIn(n.lastChild) : n)

/** the decimal symbol of the document, where that says it: `","` */
const symbolOf = (cs: CSSStyleDeclaration) => cs.getPropertyValue('--docx-decimal').trim().slice(1, -1) || undefined

/** the text between the tab `from` and the tab `to` (the end of the paragraph without one), up to a line break */
function textBetween(pel: HTMLElement, from: HTMLElement, to: HTMLElement | undefined): string {
  const walker = pel.ownerDocument.createTreeWalker(pel, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  walker.currentNode = from
  let out = ''
  for (let n = walker.nextNode(); n && n !== to && !out.includes('\n'); n = walker.nextNode()) {
    if (n.nodeType === 3 && !from.contains(n)) out += n.nodeValue
    // (a slide's line break)
    else if (n.nodeName === 'BR') break
  }
  return out.split('\n', 1)[0]
}

/**
 * The elements that hold the text between the tab `from` and the tab `to` (the end of the line or paragraph without
 * one); undefined where text of it is not in elements of its own.
 */
function heldBy(pel: HTMLElement, from: HTMLElement, to: HTMLElement | undefined): HTMLElement[] | undefined {
  const out: HTMLElement[] = []
  /** the siblings from `n` on: 1 when the text ends in them, -1 when it cannot be told apart */
  const along = (n: ChildNode | null): number => {
    for (; n; n = n.nextSibling) {
      if (n === to) return 1
      if (n.nodeType === 3 && n.nodeValue) return -1
      if (n.nodeType !== 1) continue
      if (to && n.contains(to)) return along(n.firstChild)
      out.push(n as HTMLElement)
      if ((n as Element).matches('[data-obj]')) continue
      const br = n.textContent!.indexOf('\n')
      if (br >= 0) return br === n.textContent!.length - 1 ? 1 : -1
    }
    return 0
  }
  for (let n: HTMLElement = from; n !== pel; n = n.parentElement!) {
    const end = along(n.nextSibling)
    if (end) return end > 0 ? out : undefined
  }
  return out
}

/** whether a line break stands between the tab `from` and the tab `to` */
function brokenBetween(pel: HTMLElement, from: HTMLElement, to: HTMLElement): boolean {
  const walker = pel.ownerDocument.createTreeWalker(pel, NodeFilter.SHOW_TEXT)
  walker.currentNode = from
  for (let n = walker.nextNode(); n && !to.contains(n); n = walker.nextNode()) if (n.nodeValue!.includes('\n')) return true
  return false
}

/** moves the elements `by` px to the right of where the line has them */
function hold(els: HTMLElement[], by: number) {
  for (const el of els) {
    el.dataset.held = ''
    el.style.setProperty('--docx-held', `${by.toFixed(2)}px`)
  }
}

/**
 * The layout of one paragraph's tabs, as steps: each reads the page and hands back what to write for it, so that the
 * paragraphs of a text can be read together before any is written (see `layoutParas`).
 */
function* tabSteps(pel: HTMLElement): Generator<() => void, void> {
  const tabs = tabsOf(pel)
  if (!tabs.length) return
  const stops = stopsOf(pel.dataset.tabs ?? '')
  // (nothing of the page is read before the first write: that would lay it out once more)
  const doc = pel.classList.contains('de-p')
  // (what is in a cell of a right-to-left table says its own direction)
  const rtl = !!pel.closest('[dir="rtl"]:not(table)')
  // (a slide's tabs count from the paragraph's margin and the line they make is then aligned, as in its PDF: measured
  // with the line at the margin; so do those of a centred or right-aligned paragraph of a document)
  const align = !doc || (!rtl && /^(center|right)$/.test(pel.style.textAlign)) ? pel.style.textAlign : undefined
  // (a contents line whose text ends before its number: read with the room for that from the start, see below)
  const plain = doc && !rtl && pel.style.textAlignLast !== 'justify'
  const early = plain && parseFloat(pel.style.paddingRight) > 0 && (stops.length ? stops[stops.length - 1].a : tabs[0].dataset.ptab) === 'right'
  // (between two words of the other direction the gap of a tab would be a space of theirs: the columns of a header are
  // held apart by a mark of the paragraph's direction. Not with ordinary tabs, where the caret has to pass it)
  const dir = tabs.some((t) => t.dataset.ptab) ? (rtl ? 'rtl' : 'ltr') : undefined
  yield () => {
    if (align !== undefined) pel.style.textAlign = 'start'
    for (const t of tabs) {
      t.dataset.on = ''
      if (dir) t.dataset.dir = dir
      else delete t.dataset.dir
      t.style.setProperty('--docx-gap', '0px')
      if (t.style.marginLeft) t.style.marginLeft = ''
    }
    if (early) tabs[0].style.marginLeft = `${-ROOM}px`
  }
  const cs = (pel.ownerDocument.defaultView ?? window).getComputedStyle(pel)
  const px = (v: string) => parseFloat(v) || 0
  // the text margins, and the paragraph's indents inside them (px of the page, before its zoom); one below zero is a
  // margin of the element, which then starts before the text margin or ends after it. (In a right-to-left paragraph
  // everything is measured from the right)
  const [outL, outR] = (rtl ? [cs.marginRight, cs.marginLeft] : [cs.marginLeft, cs.marginRight]).map((v) => Math.min(0, px(v)))
  const edge = px(rtl ? cs.borderRightWidth : cs.borderLeftWidth) - outL
  // (as wide as it is laid out: offsetWidth and clientWidth are rounded, and text at the right edge of a paragraph taken
  // for wider than it is goes to the next line)
  const borders = px(cs.borderLeftWidth) + px(cs.borderRightWidth)
  const full = px(cs.width) ? px(cs.width) + (cs.boxSizing === 'border-box' ? 0 : px(cs.paddingLeft) + px(cs.paddingRight) + borders) : pel.offsetWidth
  const width = full - borders + outL + outR
  const indL = px(rtl ? cs.paddingRight : cs.paddingLeft) + outL
  const indR = px(rtl ? cs.paddingLeft : cs.paddingRight) + outR
  const every = defaultStop(cs.tabSize)
  const symbol = symbolOf(cs)
  /** where the lines end, and how far out text at a stop past that may end (0: not at all, as where every line is stretched) */
  const right = width - indR
  const most = !plain || cs.direction === 'rtl' ? 0 : width + (pel.closest('td, th, .de-tbox') ? 0 : (parseFloat(cs.getPropertyValue('--docx-past')) || 0) * PX)
  /** how far to the right of where the line has it the text stands since the last tab */
  let shift = 0
  /** what the tab's gap is so far */
  let had = 0
  for (const [i, t] of tabs.entries()) {
    const box = pel.getBoundingClientRect()
    const scale = full ? box.width / full : 1
    const own = t.getBoundingClientRect()
    const bare = own.width / (scale || 1) - had
    had = 0
    // (the text moved is on the line above)
    if (shift && (brokenBetween(pel, tabs[i - 1], t) || (own.top + own.bottom) / 2 > tabs[i - 1].getBoundingClientRect().bottom)) shift = 0
    /** the place of the tab, and of its stop; `out`: how far the line has it to the left of where it is */
    const place = (out: number) => {
      const at = t.getBoundingClientRect()
      const x = (rtl ? box.right - at.right : at.left - box.left) / (scale || 1) - edge + out
      const abs = t.dataset.ptab
      if (abs) {
        const [a, b] = t.dataset.rel === 'indent' ? [indL, width - indR] : [0, width]
        return { x, stop: { pos: abs === 'center' ? (a + b) / 2 : abs === 'right' ? b : a, a: abs } as Stop, leader: undefined }
      }
      // the next stop set; past the last one, the next default stop (they count from the text margin)
      const set = stops.find((s) => s.pos > x + 0.5)
      // (a hanging indent is a stop too: the text after a tab on the first line starts where the other lines do)
      const stop: Stop = x < indL - 0.5 && !(set && set.pos <= indL + 0.5) ? { pos: indL, a: 'left' } : (set ?? { pos: (Math.floor((x + 0.5) / every) + 1) * every, a: 'left' })
      return { x, stop, leader: stop.ld }
    }
    const next = tabs[i + 1]
    /** the gap before the text at a stop, and how wide all of the text is */
    const gapTo = ({ x, stop }: { x: number; stop: Stop }): [w: number, all: number] => {
      if (stop.a !== 'center' && stop.a !== 'right' && stop.a !== 'decimal') return [stop.pos - x, 0]
      const all = widthBetween(pel, t, next) / (scale || 1)
      // (a number without a decimal symbol ends at the stop)
      const upTo = stop.a === 'decimal' ? decimalAt(textBetween(pel, t, next), symbol) : -1
      const seg = upTo < 0 ? all : widthBetween(pel, t, next, upTo) / (scale || 1)
      const gap = stop.pos - x - (stop.a === 'center' ? seg / 2 : seg)
      // (text that ends at the edge: a browser rounds what it lays out, a hair too long and it is on the next line)
      const over = x + gap + all - right + 0.05
      return [all && over > 0 && over < 1 ? gap - over : gap, all]
    }
    let at!: ReturnType<typeof place>
    let w = 0
    /** the tab's margin: it takes back how far the text before it was moved, unless the text after it is as well */
    let margin = 0
    let held: HTMLElement[] | undefined
    /** the text goes to a stop past the edge, and ends where it may (read with room for all of it on the line) */
    const holds = () => {
      const there = place(shift + ROOM)
      const [gap, text] = gapTo(there)
      const end = there.x + gap + text
      if (!text || gap <= 0 || end <= right || end > most + 0.5 || !(held = heldBy(pel, t, next))) return false
      ;[at, w, margin] = [there, gap, Math.min(shift, right - 0.5 - (there.x - shift) - gap - text)]
      return true
    }
    const tried = early && !i
    if (!tried || !holds()) {
      if (tried) yield () => (t.style.marginLeft = '')
      at = place(shift)
      const [gap, all] = gapTo(at)
      w = gap
      if (!tried && all && at.stop.pos + (at.stop.a === 'right' ? 0 : all) > right && at.stop.pos <= most + 0.5) {
        yield () => (t.style.marginLeft = `${-ROOM}px`)
        holds()
      }
    }
    // (after text past the edge there is no room but at a stop further out: the tab ends the line)
    if (!held && shift) w = 0
    const by = shift - margin
    shift = held ? by : 0
    // (and the next tab, which is not laid out yet, takes no room there: it would take the text before it along to the next line)
    const after = held && next && (next.getBoundingClientRect().width / (scale || 1))
    if (after) had = -after
    const { leader } = at
    const abs = t.dataset.ptab
    // the gap is a no-break space (see .de-tabchar): what it lacks to be that wide is added to it
    const gap = `${(Math.max(0, w) - bare).toFixed(2)}px`
    yield () => {
      if (!abs) {
        if (leader) t.dataset.ld = leader
        else delete t.dataset.ld
      }
      t.style.setProperty('--docx-gap', gap)
      t.style.marginLeft = margin ? `${margin.toFixed(2)}px` : ''
      if (by > 0.01) hold([t, ...(held ?? [])], by)
      if (after) next.style.setProperty('--docx-gap', `${(-after).toFixed(2)}px`)
    }
  }
  if (align !== undefined) yield () => (pel.style.textAlign = align)
}

/**
 * Lays out the tabs of paragraphs that do not move one another's text sideways: the first tab of each, then the second
 * of each, so that the page is laid out once for every tab of the longest line and not once for every tab.
 */
export function layoutParas(paras: Iterable<HTMLElement>) {
  let live = Array.from(paras, tabSteps)
  while (live.length) {
    const writes: (() => void)[] = []
    live = live.filter((p) => {
      const step = p.next()
      if (step.done) return false
      writes.push(step.value)
      return true
    })
    for (const write of writes) write()
  }
}

/**
 * What `layoutMarkers` needs of a list item: "place of its number,hanging indent;stops" (pt), the indent being one of the
 * stops. A stop the text does not start at has its kind after its place: `300r`, `300c`, `300d`.
 */
export function markAttr(ps: ParaStyle, hang: number): string {
  const indL = ps.indL ?? 0
  const kind: Record<string, string> = { right: 'r', center: 'c', decimal: 'd' }
  const stops = (ps.tabs ?? []).filter((t) => t.a !== 'clear').map((t) => ({ pos: t.pos, a: kind[t.a] ?? '' }))
  if (hang) stops.push({ pos: indL, a: '' })
  return `${+(indL + (ps.indFirst ?? 0)).toFixed(2)},${hang};${stops.sort((a, b) => a.pos - b.pos).map((x) => +x.pos.toFixed(2) + x.a).join(',')}`
}

/** the paragraph of a number's box */
const paraOf = (box: HTMLElement) => box.parentElement!.parentElement!

const tabsOf = (pel: HTMLElement) => Array.from(pel.querySelectorAll<HTMLElement>('.de-tabchar')).filter((t) => t.closest('.de-p, [data-tabs]') === pel)

/** where a line may end inside a text without spaces, or at one (not a no-break space): a hyphen, an ideograph */
const LINE_END = /[^\S\u00a0\u202f\u2007]|[\u00ad\u200b\u2010\u2013\u2014\u2e80-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef-]|[\ud840-\ud8ff]/

/** whether the first word after the number of a list item is longer than a line (it is cut then, wherever it begins) */
function longWord(marker: HTMLElement, pel: HTMLElement, range: Range, scale: number): boolean {
  const walker = pel.ownerDocument.createTreeWalker(pel, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  walker.currentNode = marker
  let w = 0
  /** the bottom of the line it begins on */
  let line: number | undefined
  let cut = false
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (marker.contains(n)) continue
    if (n.nodeType === 1) {
      if ((n as Element).matches('[data-obj], img, math, svg')) break
      continue
    }
    const text = n.nodeValue!
    const end = text.search(LINE_END)
    range.setStart(n, 0)
    range.setEnd(n, end < 0 ? text.length : end)
    const rects = range.getClientRects()
    for (const r of rects) {
      w += r.width
      // (it goes on on another line, inside this run or with this one)
      if (line === undefined) line = r.bottom
      else if ((r.top + r.bottom) / 2 > line) cut = true
    }
    if (end >= 0) break
  }
  // (one that stands on one line is not: most are)
  if (!cut) return false
  const cs = (pel.ownerDocument.defaultView ?? window).getComputedStyle(pel)
  return w / scale > pel.clientWidth - (parseFloat(cs.paddingLeft) || 0) - (parseFloat(cs.paddingRight) || 0) + 0.5
}

/**
 * The room the numbers of list items take (`data-mark`): up to the tab stop after them. That is the hanging indent, which
 * the page has them at already, unless the number is wider or a stop is set before it. The text ends at a right stop, is
 * centred on a centre one, has its decimal point at a decimal one, as after any tab. The numbers are all read before
 * any is written: the page is laid out once for a list, however long (twice where such a stop is one's). An item that
 * begins with a word longer than a line begins it beside its number (`data-keep`).
 */
function layoutMarkers(root: ParentNode) {
  const markers = Array.from(root.querySelectorAll<HTMLElement>('.de-marker'))
  const all = Array.from(root.querySelectorAll<HTMLElement>('.de-marker-box[data-mark]'))
  const pel = markers[0]?.parentElement
  if (!pel) return
  const range = pel.ownerDocument.createRange()
  const scale = (pel.offsetWidth && pel.getBoundingClientRect().width / pel.offsetWidth) || 1
  const keep = markers.map((m) => longWord(m, m.parentElement!, range, scale))
  const cs = (pel.ownerDocument.defaultView ?? window).getComputedStyle(pel)
  const every = defaultStop(cs.tabSize)
  const symbol = symbolOf(cs)
  const known = new Map<string, { at: number; hang: number; stops: { pos: number; a: string }[] }>()
  const read = (attr: string) => {
    const [own, stops] = attr.split(';')
    const [at, hang] = own.split(',').map(Number)
    const v = { at: at * PX, hang, stops: stops ? stops.split(',').map((x) => ({ pos: parseFloat(x) * PX, a: /[rcd]$/.exec(x)?.[0] ?? '' })) : [] }
    known.set(attr, v)
    return v
  }
  /** those whose text does not start at their stop: the number's width, the way from its end to the stop, the stop's kind */
  const later: { el: HTMLElement; w: number; way: number; a: string; tabs: HTMLElement[] }[] = []
  const takes = all.map((el): [room: string, half?: string] => {
    const num = el.firstElementChild as HTMLElement | null
    const jc = num?.dataset.jc
    range.selectNodeContents(num ?? el)
    const w = jc === 'right' ? 0 : range.getBoundingClientRect().width / scale / (jc ? 2 : 1)
    const half = jc === 'center' ? `${w.toFixed(2)}px` : undefined
    const attr = el.dataset.mark!
    if (!attr) return ['', half]
    const { at, hang, stops } = known.get(attr) ?? read(attr)
    const x = at + w + 0.01
    const stop = stops.find((s) => s.pos > x)
    if (stop?.a) {
      later.push({ el, w, way: stop.pos - at - w, a: stop.a, tabs: tabsOf(paraOf(el)) })
      return ['0px', half]
    }
    const to = stop?.pos ?? (Math.floor(x / every) + 1) * every
    return [Math.abs(to - at - hang * PX) < 0.05 ? `${hang}pt` : `${(to - at).toFixed(2)}px`, half]
  })
  markers.forEach((m, i) => m.hasAttribute('data-keep') !== keep[i] && m.toggleAttribute('data-keep', keep[i]))
  all.forEach((el, i) => {
    const [room, half] = takes[i]
    if (el.style.minWidth !== room) el.style.minWidth = room
    if (half !== undefined) (el.firstElementChild as HTMLElement).style.width = half
  })
  // (the text up to the next tab, whose own gap, laid out after this, is not to push it to the next line)
  for (const { tabs } of later) {
    for (const t of tabs) {
      t.dataset.on = ''
      t.style.setProperty('--docx-gap', '0px')
    }
  }
  const rooms = later.map(({ el, w, way, a, tabs }) => {
    const pel = paraOf(el)
    const seg = widthBetween(pel, el, tabs[0], a === 'd' ? decimalAt(textBetween(pel, el, tabs[0]), symbol) : -1) / scale
    return `${(w + Math.max(0, way - (a === 'c' ? seg / 2 : seg))).toFixed(2)}px`
  })
  later.forEach(({ el }, i) => (el.style.minWidth = rooms[i]))
}

/** lays out the numbers of list items under `root`, and the tabs of every paragraph whose tabs are elements (`data-tabs`: see `ParaView`) */
export function layoutTabs(root: ParentNode | null | undefined) {
  if (!root) return
  for (const el of root.querySelectorAll<HTMLElement>('[data-held]')) {
    delete el.dataset.held
    el.style.removeProperty('--docx-held')
    if (el.style.marginLeft) el.style.marginLeft = ''
  }
  layoutMarkers(root)
  // (those of the page together; one in a table or a text box may move what is beside it)
  const apart: HTMLElement[] = []
  const paras = Array.from(root.querySelectorAll<HTMLElement>('.de-p[data-tabs]')).filter((p) => !p.closest('table, .de-tbox') || !apart.push(p))
  layoutParas(paras)
  for (const pel of apart) layoutParas([pel])
}

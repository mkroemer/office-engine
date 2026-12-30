/**
 * The notes of a PDF file: sticky notes, and what was written to a highlight, a drawing, a stamp… (the text of
 * annotations, which pdf.js does not draw). Each has a mark on its page, which opens a card with the text, who wrote it
 * and when, and the replies to it.
 */
import { memo, useEffect, useLayoutEffect, useRef, type CSSProperties, type KeyboardEvent, type RefObject } from 'react'
import type { PDFPageProxy } from 'pdfjs-dist'
import { Icon } from '../edit/Toolbar'
import { langOf, useStrings, type Strings } from '../strings'
import type { PdfJs } from './pdfjs'

/** a box on the page, in percent of its width and height: left, top, width, height */
type Box = [number, number, number, number]

export interface NoteText {
  text: string
  author: string
  /** when it was last changed */
  at?: Date
}

export interface PdfNote {
  id: string
  /** how it is marked: as a note (nothing of it is drawn on the page), over the picture the file gives of one, or beside what it is about */
  mark: 'note' | 'drawn' | 'beside'
  box: Box
  /** where a mark beside it stands */
  corner: [number, number]
  /** the lines of text it marks: a click on one of them opens it */
  lines: Box[]
  /** a note's own color, `rgb(…)` */
  color?: string
  /** the note, and the replies to it */
  texts: NoteText[]
}

/** the annotations people write notes with (links, form fields and media have a text for other purposes) */
const KINDS = new Set(['Text', 'FreeText', 'Line', 'Square', 'Circle', 'Polygon', 'PolyLine', 'Highlight', 'Underline', 'Squiggly', 'StrikeOut', 'Caret', 'Stamp', 'Ink', 'FileAttachment', 'Redact'])
/** the flag of an annotation that is not shown */
const HIDDEN = 2
const LINES = new Set(['Highlight', 'Underline', 'Squiggly', 'StrikeOut'])

type Annotation = Record<string, unknown> & { id: string; subtype: string; rect: number[] }

const strOf = (v: unknown) => {
  const s = (v as { str?: unknown } | null | undefined)?.str
  return typeof s === 'string' ? s.replace(/\r\n?/g, '\n').trim() : ''
}

/** the notes among a page's annotations, in the order of the file */
export function notesOf(annotations: Record<string, unknown>[], page: PDFPageProxy, lib: PdfJs): PdfNote[] {
  const all = new Map<string, Annotation>()
  for (const a of annotations) if (KINDS.has(String(a.subtype)) && Array.isArray(a.rect) && typeof a.id === 'string') all.set(a.id, a as Annotation)
  /** the annotation a reply, or a part of a group, belongs to in the end (kept for all on the way: each may answer the one before it) */
  const roots = new Map<Annotation, Annotation>()
  const rootOf = (a: Annotation): Annotation => {
    const way = new Set<Annotation>()
    let root = a
    for (let up: Annotation | undefined = a; up && !way.has(up); up = all.get(String(up.inReplyTo))) {
      const known = roots.get(up)
      root = known ?? up
      if (known) break
      way.add(up)
    }
    for (const x of way) roots.set(x, root)
    return root
  }
  const threads = new Map<Annotation, Annotation[]>()
  for (const a of all.values()) {
    const root = rootOf(a)
    const list = threads.get(root)
    if (list) list.push(a)
    else threads.set(root, [a])
  }

  const vp = page.getViewport({ scale: 1 })
  const boxOf = (r: ArrayLike<number>): Box => {
    const [x1, y1, x2, y2] = vp.convertToViewportRectangle(Array.from(r))
    return [(Math.min(x1, x2) / vp.width) * 100, (Math.min(y1, y2) / vp.height) * 100, (Math.abs(x2 - x1) / vp.width) * 100, (Math.abs(y2 - y1) / vp.height) * 100]
  }
  /** the lines of text an annotation marks: four corners each */
  const linesOf = (a: Annotation): Box[] => {
    const q = a.quadPoints as ArrayLike<number> | undefined
    if (!LINES.has(a.subtype) || !q || typeof q[0] !== 'number') return []
    const out: Box[] = []
    for (let i = 0; i + 8 <= q.length; i += 8) {
      const xs = [q[i], q[i + 2], q[i + 4], q[i + 6]]
      const ys = [q[i + 1], q[i + 3], q[i + 5], q[i + 7]]
      out.push(boxOf([Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)]))
    }
    return out
  }
  const links = annotations.filter((a) => a.subtype === 'Link' && Array.isArray(a.rect)).map((a) => boxOf(a.rect as number[]))
  const [mw, mh] = [(18 / vp.width) * 100, (18 / vp.height) * 100]
  /** the corner a mark beside `b` stands on: the upper right one, or the next that has no link, which it would lie over */
  const cornerOf = ([l, t, w, h]: Box): [number, number] => {
    const corners: [number, number][] = [[l + w, t], [l, t], [l + w, t + h], [l, t + h]]
    return corners.find(([x, y]) => !links.some(([x0, y0, lw, lh]) => x + mw > x0 && x - mw < x0 + lw && y + mh > y0 && y - mh < y0 + lh)) ?? corners[0]
  }
  const dateOf = (v: unknown) => {
    const d = typeof v === 'string' ? lib.PDFDateString?.toDateObject(v) : null
    return d && !isNaN(d.getTime()) ? d : undefined
  }

  /** something of a box is on the page (what is not, the page cuts off) */
  const onPage = ([l, t, w, h]: Box) => l < 100 && t < 100 && l + w > 0 && t + h > 0

  const out: PdfNote[] = []
  for (const [root, members] of threads) {
    // (a reply is often hidden itself, as Acrobat writes them: it is read with what it answers)
    if (Number(root.annotationFlags) & HIDDEN) continue
    // (part of a group: it has the words of what it belongs to; "accepted", "marked": a state somebody gave it, no words)
    const said = members.filter((a) => a !== root && a.replyType !== 'Group' && !a.stateModel)
    const read = (a: Annotation): NoteText => ({ text: strOf(a.contentsObj) || strOf(a.richText), author: strOf(a.titleObj), at: dateOf(a.modificationDate) ?? dateOf(a.creationDate) })
    const own = read(root)
    const replies = said.map(read).filter((x) => x.text)
    // (by their time; in the order of the file while one has none)
    if (replies.every((x) => x.at)) replies.sort((x, y) => +x.at! - +y.at!)
    const sticky = root.subtype === 'Text'
    // (a text box: its words are on the page)
    if (!replies.length && (root.subtype === 'FreeText' || (!own.text && !sticky))) continue
    const c = root.color as ArrayLike<number> | null | undefined
    out.push({
      id: root.id,
      mark: !sticky ? 'beside' : root.hasAppearance && onPage(boxOf(root.rect)) ? 'drawn' : 'note',
      box: boxOf(root.rect),
      corner: cornerOf(boxOf(root.rect)),
      lines: members.flatMap(linesOf),
      color: sticky && c && c.length === 3 ? `rgb(${c[0]}, ${c[1]}, ${c[2]})` : undefined,
      texts: [own, ...replies],
    })
  }
  return out
}

/** the note whose marked text is at a point of the page (in percent) */
export const noteAt = (notes: readonly PdfNote[], x: number, y: number) => notes.find((n) => n.lines.some(([l, t, w, h]) => x >= l && x <= l + w && y >= t && y <= t + h))

/** what a note is called: who wrote it */
const nameOf = (n: PdfNote, t: Strings) => (n.texts[0].author ? t.pdf.noteBy(n.texts[0].author) : t.pdf.note)

/** a note, and the page it is on */
export interface OpenNote {
  page: number
  note: PdfNote
}

/** a note that names no color: the yellow of paper ones, as other readers draw it */
const PAPER_NOTE = '#ffd43b'

/** Something with the keyboard goes (a page scrolled away with its marks, a card closed by the host): `.de-pdf` has it then, whose keys go on. */
function useFocusGivenBack(ref: RefObject<HTMLElement | null>) {
  useLayoutEffect(() => {
    const el = ref.current
    const pages = el?.closest<HTMLElement>('.de-pdf')
    return () => {
      if (el?.contains((el.getRootNode() as Document | ShadowRoot).activeElement)) pages?.focus({ preventScroll: true })
    }
  }, [ref])
}

/** the marks of a page's notes */
export const NoteMarks = memo(function NoteMarks({ notes, open, onOpen }: { notes: PdfNote[]; open?: string; onOpen: (n: PdfNote) => void }) {
  const t = useStrings()
  const ref = useRef<HTMLDivElement>(null)
  useFocusGivenBack(ref)
  return (
    <div ref={ref} className="de-pdf-notes">
      {notes.map((n) => {
        const [l, top, w, h] = n.box
        // (its size does not follow the zoom, so that it can be seen and hit in a small page: it is placed by its middle)
        const style: CSSProperties = n.mark === 'drawn' ? { left: `${l}%`, top: `${top}%`, width: `${w}%`, height: `${h}%` } : { ['--x' as string]: `${n.mark === 'note' ? l + w / 2 : n.corner[0]}%`, ['--y' as string]: `${n.mark === 'note' ? top + h / 2 : n.corner[1]}%`, ['--note' as string]: n.color ?? PAPER_NOTE }
        // (a double click opens it, as in other readers: its second click does not close it again)
        return (
          <button key={n.id} type="button" lang={langOf(t)} className={`de-pdf-note de-pdf-note-${n.mark}`} style={style} data-note={n.id} aria-haspopup="dialog" aria-expanded={open === n.id} aria-label={[nameOf(n, t), n.texts[0].text.slice(0, 200)].filter(Boolean).join(': ')} onClick={(e) => e.detail < 2 && onOpen(n)}>
            {n.mark !== 'drawn' && <Icon name="comment" size={n.mark === 'note' ? 18 : 12} />}
          </button>
        )
      })}
    </div>
  )
})

const EDGE = 8

/** where the mark of a note is on a page of `pw` × `ph` pixels, as the style sheet puts it: all of it on the page, however far outside the file has the note */
export function markBox(note: PdfNote, pw: number, ph: number): Box {
  const [l, t, w, h] = note.box
  if (note.mark === 'drawn') return [(l * pw) / 100, (t * ph) / 100, (w * pw) / 100, (h * ph) / 100]
  const size = note.mark === 'note' ? 24 : 18
  const [x, y] = note.mark === 'note' ? [l + w / 2, t + h / 2] : note.corner
  const on = (at: number, side: number) => Math.max(0, Math.min((at * side) / 100 - size / 2, side - size))
  return [on(x, pw), on(y, ph), size, size]
}

/** how much of a box is in view: 0 nothing, 1 a part, 2 all of it */
const inView = ([x, y, w, h]: Box, { scrollLeft: l, scrollTop: t, clientWidth: vw, clientHeight: vh }: HTMLElement) =>
  x >= l && y >= t && x + w <= l + vw && y + h <= t + vh ? 2 : x < l + vw && x + w > l && y < t + vh && y + h > t ? 1 : 0

/** an open note as it was last placed, or scrolled to */
export interface Placed {
  note: PdfNote
  /** its mark, in the pixels of the box that scrolls, and the scale of its page */
  at: Box
  scale: number
  /** how much of the mark is in view, and whether all of the card is (see `lookAtNote`) */
  mark: 0 | 1 | 2
  card: boolean
}

/** what of an open note is in view now */
export function lookAtNote(el: HTMLElement, at: Box, scroller: HTMLElement): Pick<Placed, 'mark' | 'card'> {
  return { mark: inView(at, scroller), card: inView([el.offsetLeft, el.offsetTop, el.offsetWidth, el.offsetHeight], scroller) === 2 }
}

/**
 * Puts the card of a note under its mark or over it, in the view. `was`: it is open already, and a zoom or another size
 * of the window moved its mark. A mark that was in view stays there, and the view goes as far as that takes. One that was
 * not is left alone: the view stays, the card where it is beside the mark (in the view, if all of it was).
 */
export function placeCard(el: HTMLElement, at: Box, scale: number, scroller: HTMLElement, was?: Placed) {
  const [x, y, w, h] = at
  const { clientWidth: vw, clientHeight: vh } = scroller
  // (from where it was put last: its size does not depend on that, and it is asked before the size may change)
  const [dx, dy] = was ? [el.offsetLeft - was.at[0], el.offsetTop - was.at[1]] : [0, 0]
  el.style.maxWidth = `${vw - EDGE * 2}px`
  el.style.maxHeight = `${Math.min(360, vh - EDGE * 2)}px`
  // (where it was, it may keep the view from being as narrow as the pages are now)
  el.style.left = el.style.top = '0px'
  const [cw, ch] = [el.offsetWidth, el.offsetHeight]
  if (was && inView(at, scroller) < was.mark) {
    const near = (from: number, at: number, side: number, view: number) => (at < from || at + side > from + view ? Math.max(Math.min(from, at - EDGE), at + side + EDGE - view) : from)
    const [left, top] = [near(scroller.scrollLeft, x, w, vw), near(scroller.scrollTop, y, h, vh)]
    scroller.scrollLeft = left
    scroller.scrollTop = top
  }
  const [sx, sy] = [scroller.scrollLeft, scroller.scrollTop]
  const under = y + h + 6
  const over = y - 6 - ch
  let [left, top] = [x, under + ch <= sy + vh - EDGE || over < sy + EDGE ? under : over]
  const away = was && !inView(at, scroller)
  if (away) {
    const same = was.scale === scale
    // (no farther than the pages go: they would scroll on)
    left = Math.max(EDGE, Math.min(same ? x + dx : x + Math.min(0, Math.max(dx, w - cw)), scroller.scrollWidth - cw - EDGE))
    top = Math.max(EDGE, Math.min(same ? y + dy : dy < 0 && over > EDGE ? over : under, scroller.scrollHeight - ch - EDGE))
  }
  if (!away || was.card) {
    // (the mark in view, and room for the card neither under it nor over it: beside, as far down as it goes)
    left = Math.max(sx + EDGE, Math.min(left, sx + vw - cw - EDGE))
    top = Math.max(sy + EDGE, Math.min(top, sy + vh - ch - EDGE))
  }
  el.style.left = `${left}px`
  el.style.top = `${top}px`
}

/**
 * The text of a note (`PdfPages` puts it at its mark, once the view is where it belongs). It has the keyboard while it is
 * open (a long one is scrolled with it) and gives it back: Escape, its button, a press elsewhere.
 * (memo: it may hold thousands of replies, and is not drawn again as the pages are scrolled)
 */
export const NoteCard = memo(function NoteCard({ note, card, scroller, onClose }: { note: PdfNote; card: RefObject<HTMLDivElement | null>; scroller: HTMLElement; onClose: (back: boolean) => void }) {
  const t = useStrings()
  useFocusGivenBack(card)
  useEffect(() => card.current?.focus({ preventScroll: true }), [note, card])
  useEffect(() => {
    const win = scroller.ownerDocument.defaultView
    const away = (e: MouseEvent) => {
      // (its own mark closes it by the click; another viewer of the same file has marks of the same names)
      if (!e.composedPath().some((el) => el === card.current || ((el as HTMLElement).dataset?.note === note.id && scroller.contains(el as HTMLElement)))) onClose(false)
    }
    win?.addEventListener('mousedown', away, true)
    return () => win?.removeEventListener('mousedown', away, true)
  }, [note, card, scroller, onClose])

  const onKeyDown = (e: KeyboardEvent) => {
    if (e.key === 'Escape') {
      e.preventDefault()
      e.stopPropagation()
      onClose(true)
    } else if (e.key === 'Tab') {
      // (to its button, then on from its mark, to the next one)
      if (e.shiftKey || e.target !== card.current) onClose(true)
    } else if (e.key === 'Home' || e.key === 'End') e.stopPropagation() // (of the card, not of the file)
  }
  // (a name and the text are in a language of their own)
  return (
    <div ref={card} className="de-pdf-card" role="dialog" lang={langOf(t)} aria-label={nameOf(note, t)} tabIndex={-1} onKeyDown={onKeyDown}>
      <button type="button" className="de-tb de-pdf-card-close" title={t.pdf.noteClose} aria-label={t.pdf.noteClose} onClick={() => onClose(true)}>
        <Icon name="close" size={16} />
      </button>
      {note.texts.map((x, i) => (
        <div key={i} className="de-pdf-card-part">
          <div className="de-pdf-card-by">
            <strong dir="auto" lang={x.author ? '' : undefined}>
              {x.author || t.pdf.note}
            </strong>
            {x.at && <time dateTime={x.at.toISOString()}>{x.at.toLocaleString(t.locale, { dateStyle: 'medium', timeStyle: 'short' })}</time>}
          </div>
          <div className="de-pdf-card-text" dir="auto" lang={x.text ? '' : undefined}>
            {x.text || <em>{t.pdf.noteEmpty}</em>}
          </div>
        </div>
      ))}
    </div>
  )
})

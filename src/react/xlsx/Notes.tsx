/** Notes and comments on the grid itself: the card beside a cell the pointer rests on, and the notes set to stay visible. */
import { useEffect, useRef, useState, type CSSProperties } from 'react'
import { useIsoLayoutEffect } from '../common/hooks'
import type { CommentThread } from '../../core/comments'
import type { DocumentClient } from '../../core/worker/client'
import type { NoteBox } from '../../core/xlsx/comments'
import type { Start } from './XlsxView'

/** the pointer rests this long on a cell before its note is shown: moving over a sheet shows none */
const REST_MS = 350

/** the notes of the sheet at `path` that stay visible, read again when a comment changed (`rev` counts that) */
export function useNoteBoxes(client: DocumentClient, sheet: number, path: string | undefined, rev: number): NoteBox[] {
  const [boxes, setBoxes] = useState<{ path?: string; list: NoteBox[] }>({ list: [] })
  useEffect(() => {
    let live = true
    client.call('xlsx.noteBoxes', sheet).then(
      (list) => live && setBoxes((was) => (was.path === path && !was.list.length && !list.length ? was : { path, list })),
      (e: Error) => console.warn('[office-engine] notes not read:', e.message),
    )
    return () => {
      live = false
    }
  }, [client, path, rev]) // eslint-disable-line react-hooks/exhaustive-deps
  return boxes.path === path ? boxes.list : []
}

export interface ShownNote extends Pick<NoteBox, 'from' | 'to'> {
  id: string
  /** the cell it is on now */
  r: number
  c: number
  author?: string
  text: string
  fill?: string
}

/** the notes to draw: those that still are as the file has them, their boxes moved as far as their cells were */
export function shownNotes(boxes: NoteBox[], threads: readonly CommentThread[]): ShownNote[] {
  const byId = new Map(threads.map((t) => [t.root.id, t]))
  return boxes.flatMap((b) => {
    const t = byId.get(b.id)
    const at = t?.root.at
    if (!t || t.replies.length || t.root.done || t.root.text !== b.text || !at || !('sheet' in at)) return []
    const move = <P extends NoteBox['from']>(p: P) => ({ ...p, r: Math.max(0, p.r + at.r - b.r), c: Math.max(0, p.c + at.c - b.c) })
    return [{ id: b.id, r: at.r, c: at.c, from: move(b.from), to: move(b.to), text: b.text, fill: b.fill, ...(b.named ? { author: t.root.author.name } : {}) }]
  })
}

/** a note that stays visible, and the line from the corner of its cell (`tip`) to it; px of the pane */
export function NoteOnSheet({ note, box, tip, start }: { note: ShownNote; box: { x: number; y: number; w: number; h: number }; tip: { x: number; y: number }; start: Start }) {
  const to = { x: tip.x <= box.x + box.w / 2 ? box.x : box.x + box.w, y: Math.max(box.y, Math.min(tip.y, box.y + box.h)) }
  return (
    <>
      <svg className="de-note-line" width="1" height="1" aria-hidden>
        <line x1={tip.x} y1={tip.y} x2={to.x} y2={to.y} />
      </svg>
      <div className="de-note" role="note" data-note={note.id} dir="auto" style={{ [start]: box.x, top: box.y, width: box.w, height: box.h, background: note.fill }}>
        {note.author && <b dir="auto">{note.author}:{'\n'}</b>}
        {note.text}
      </div>
    </>
  )
}

/** the thread a cell is asked to show, `REST_MS` after the pointer (or the active cell) came to it */
export function useResting() {
  const [shown, setShown] = useState<string | null>(null)
  const due = useRef<{ id: string; timer: ReturnType<typeof setTimeout> } | null>(null)
  const at = useRef<string | null>(null)
  /** the pointer is on a cell with thread `id` (null: on none) */
  const rest = (id: string | null) => {
    if (at.current === id) return
    at.current = id
    if (due.current) clearTimeout(due.current.timer)
    due.current = null
    if (shown !== null) setShown(null)
    if (id !== null) due.current = { id, timer: setTimeout(() => setShown(id), REST_MS) }
  }
  /** not shown now; asked for again only from another cell */
  const hide = () => {
    if (due.current) clearTimeout(due.current.timer)
    due.current = null
    if (shown !== null) setShown(null)
  }
  useEffect(() => () => void (due.current && clearTimeout(due.current.timer)), [])
  return { shown, rest, hide }
}

/** whether a note is drawn on the sheet in `grid`, and its text ends inside its box */
export function fitsItsBox(grid: HTMLElement | null, id: string): boolean {
  const el = grid?.querySelector(`[data-note="${CSS.escape(id)}"]`)
  return !!el && el.scrollHeight <= el.clientHeight + 1
}

const nameOf = (c: CommentThread['root']) => (c.author.name === 'Unknown' ? '' : c.author.name)

/** the note or the thread of a cell, beside it */
export function NoteCard({ thread, style }: { thread: CommentThread; style: CSSProperties }) {
  const card = useRef<HTMLDivElement>(null)
  // (more than the card is high: its last line says so. All of it is in the panel, after a click)
  const [more, setMore] = useState(false)
  useIsoLayoutEffect(() => {
    if (card.current) setMore(card.current.scrollHeight > card.current.clientHeight + 1)
  })
  return (
    <div ref={card} className="de-note-card" role="tooltip" data-more={more || undefined} style={style}>
      {[thread.root, ...thread.replies].map((c) => (
        <div key={c.id}>
          {nameOf(c) && <b dir="auto">{nameOf(c)}</b>}
          <div dir="auto">{c.text}</div>
        </div>
      ))}
    </div>
  )
}

/** the note or the thread of the selected cell for a screen reader, which reads it after the cell: not seen, and there without a wait */
export function NoteSaid({ id, thread }: { id: string; thread: CommentThread }) {
  return (
    <div id={id} hidden>
      {[thread.root, ...thread.replies].map((c) => (
        <p key={c.id}>{nameOf(c) ? `${nameOf(c)}: ${c.text}` : c.text}</p>
      ))}
    </div>
  )
}

/**
 * The room footnotes take at the foot of a page, for both who cut pages: the PDF layout (`layout/flow.ts`) and the view
 * (`react/docx/paginate.ts`). Heights are px; what a note looks like and how its lines were set is the caller's.
 *
 * No line stands on a page that has no room for the start of its note. A note that a page can hold is kept whole with
 * its line; one that no page holds below a line of text starts under it and goes on at the foot of the next pages, and
 * no more text goes on the page it starts on.
 */

/** the height of the separator above a page's footnotes, and above the endnotes: a line of the body's size (`pt`) */
export const separatorH = (pt: number): number => pt * (96 / 72) * 1.15

/** what of a note was taken into a height */
export interface NotePart<C> {
  h: number
  /** where the next part starts (undefined: all is taken) */
  next?: C
  /** nothing is taken: there is no room for any of it */
  none: boolean
}

/** a note as it is laid out: how high it is, and what of it goes into `room` px from `from` (`force`: one line at least) */
export interface NoteBody<C, P extends NotePart<C>> {
  h: number
  take(from: C | undefined, room: number, how?: { force?: boolean }): P
}

/** the foot of a page being filled */
export interface FootPage {
  /** the text's bounds */
  top: number
  bottom: number
  /** what is at its foot, and the height that takes, the separator with it */
  notes: { readonly length: number }
  notesH: number
  /** notes of the pages before go on on it: they take room from the text, and nothing is forced past them */
  carried: boolean
  /** a note goes on on the next page: no more text goes on this one */
  full: boolean
}

export interface Waiting<C, P extends NotePart<C>> {
  note: NoteBody<C, P>
  from?: C
  key: string
}

export class FootRoom<C, P extends NotePart<C>, Page extends FootPage = FootPage> {
  /** the notes (and where in them) that the pages before had no room for */
  private carry: Waiting<C, P>[] = []

  /** `placed`: puts a part of a note at the foot of `page` */
  constructor(
    private sep: number,
    private placed: (page: Page, part: P, key: string) => void,
  ) {}

  /** notes wait for a page */
  get waiting(): boolean {
    return this.carry.length > 0
  }

  /**
   * What the notes of one line add to the foot of `page` (with the separator when they are its first; `more`: others
   * go before them on it). Notes that no page holds below a line of text ask for the room of their first line only
   * (`last`: no more text goes on this page)
   */
  room(page: Page, notes: NoteBody<C, P>[], more: boolean): { h: number; last?: boolean } {
    let h = 0
    for (const n of notes) h += n.h
    // (below a note that goes on already they wait their turn)
    if (!notes.length || this.carry.length) return { h: 0 }
    const sep = !page.notes.length && !more ? this.sep : 0
    if (h + this.sep * 2 <= page.bottom - page.top) return { h: h + sep }
    return { h: notes[0].take(undefined, 0, { force: true }).h + sep, last: true }
  }

  /** whether notes stand whole below `end` on this page, as `put` puts them */
  fits(page: Page, notes: NoteBody<C, P>[], end: number): boolean {
    const { h, last } = this.room(page, notes, false)
    // (one that no page holds starts here anyway)
    return !h || !!last || end + h <= page.bottom - page.notesH + this.sep / 2 + 0.01
  }

  /** a note called by a line placed: at the foot of the page, under `end`, where the text reaches */
  add(page: Page, note: NoteBody<C, P>, key: string, end: number) {
    if (this.carry.length) this.carry.push({ note, key })
    else this.put(page, { note, key }, end)
  }

  /** puts what of a note goes above `end` at the foot of the page, the rest waits for the next one */
  private put(page: Page, w: Waiting<C, P>, end: number, force = false) {
    const sep = page.notes.length ? 0 : this.sep
    const room = page.bottom - page.notesH - sep - end
    let part = w.note.take(w.from, room, { force })
    // (the upper half of the separator's room is blank: a note that needs no more than that stays on the page)
    if (part.next !== undefined) {
      const squeezed = w.note.take(w.from, room + this.sep / 2, { force })
      if (squeezed.next === undefined) part = squeezed
    }
    if (!part.none) {
      this.placed(page, part, w.key)
      page.notesH += sep + part.h
    }
    if (part.next !== undefined) {
      this.carry.push({ note: w.note, from: part.next, key: w.key })
      page.full = true
    }
  }

  /**
   * The notes that wait, at the foot of a new page or column; `from`: where its text begins (below the top of the page
   * in a column of a section that starts further down: nothing is forced into what is above it)
   */
  open(page: Page, from = page.top) {
    const waiting = this.carry
    this.carry = []
    page.carried = waiting.length > 0
    for (const w of waiting) {
      if (this.carry.length) this.carry.push(w)
      else this.put(page, w, from, !page.notes.length && from <= page.top + 0.01)
    }
    // (they fill the page: its text starts on the next)
    page.full = this.carry.length > 0
  }
}

/**
 * A note whose lines and rows are measured: `ys`, where each begins, and the foot of the last. It is cut between any two
 * of them, as `take` of the PDF's stacks cuts its paragraphs.
 */
export function unitsBody(ys: number[]): NoteBody<number, NotePart<number> & { from: number; to: number }> {
  const n = ys.length - 1
  return {
    h: ys[n] - ys[0],
    take(from = 0, room, how) {
      let to = from
      while (to < n && ys[to + 1] - ys[from] <= room + 0.01) to++
      if (to === from && how?.force && from < n) to++
      return { from, to, h: ys[to] - ys[from], ...(to < n ? { next: to } : {}), none: to === from && from < n }
    },
  }
}

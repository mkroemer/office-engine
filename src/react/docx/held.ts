/**
 * Text something is asked for while the document can go on changing: a link whose dialog is open, a comment being
 * written. Places in it stay at their text, whoever changes the document: the user (typing goes on beside an open
 * comment box), an undo, or somebody else in the room. Each change says where the text went (the operation it is, or
 * would be, in a shared document): nothing is looked for by what it reads, as other words can read the same.
 */
import type { Block, Paragraph } from '../../core/docx/types'
import { movedIn, withoutEmpty, writtenIn } from '../../collab/docx-blocks'
import { caretPast, placeIn, rangePast, takesOut, type Place } from '../../collab/docx-caret'
import { cutsOf } from '../../collab/docx-review'
import type { BKey, DocxOp } from '../../collab/docx'
import { collapsed, linkSpan, plen, runsText, type Pos, type RRun, type Sel } from '../edit/rich'
import { mergedInto } from './cells'
import type { DocxCommit, DocxEditor } from './DocxEditor'
import { mapByDiff } from './merge'
import { parasOf, partsAt, partsIn, wholeBlocks, wholeParas } from './whole'

export interface TextHeld {
  /** the text, from its start to its end; none: a caret beside links */
  text?: [Place, Place]
  /** the caret, where one was all that was selected */
  caret?: Place
  /** it was selected from its end to its start */
  back?: true
  /** what the text says, a line for each paragraph, and the paragraphs it is in */
  said: string
  pids: number[]
  /** nothing is left of it, or other text took its place: it stays gone, also when an undo brings the text back */
  gone?: true
}

/** what a new comment covers */
export interface CommentRange extends TextHeld {
  text: [Place, Place]
  /** the text, as the comment shows it */
  quote: string
}

/** the text of a comment kept as a quote */
export const QUOTE_MAX = 200
export const quoteOf = (text: string): string => {
  const q = text.replace(/\uFFFC/g, '').replace(/\s+/g, ' ').trim()
  return q.length > QUOTE_MAX ? q.slice(0, QUOTE_MAX - 1) + '…' : q
}

/** a place of what is held: the start of its text, its end, or the caret */
type End = 0 | 1 | 'caret'
const endsOf = (h: TextHeld): [End, Place][] => [...(h.text?.map((d, i): [End, Place] => [i as 0 | 1, d]) ?? []), ...(h.caret ? [['caret', h.caret] as [End, Place]] : [])]

const textOf = (p: Paragraph) => runsText(p.runs as RRun[])
const pidsOf = (blocks: Block[]): number[] => parasOf(blocks).flatMap((p) => p.pid ?? [])

/** the change `c`, made in `blocks`, as the operation that tells where its text went (and no more than that) */
function toldOf(c: DocxCommit, blocks: Block[]): DocxOp {
  if (c.kind === 'paras') {
    const { before, next } = wholeParas(blocks, c.before, c.next)
    const cuts = cutsOf(before, next, c)
    return { t: 'paras', before: before.map((p) => p.pid!), base: before.map(textOf), next, ...(cuts ? { cuts } : {}) }
  }
  const { before, next } = wholeBlocks(blocks, c.bi, c.before, c.next)
  const set = writtenIn(before, next)
  const moved = c.moved ? movedIn(before, next, c.moved, set) : withoutEmpty(before, next)
  const same = (a: Block, b: Block) => a.t === 'tbl' && b.t === 'tbl' && (a.tid !== undefined ? a.tid === b.tid : a.item !== undefined && a.item === b.item)
  const into = next.flatMap((t) => (t.t === 'tbl' ? before.flatMap((was) => (was.t === 'tbl' && same(was, t) ? mergedInto(was, t) : [])) : []))
  const kept = new Set(pidsOf(next))
  return {
    t: 'blocks', prev: null, next,
    before: before.flatMap((b): BKey[] => (b.t === 'p' && b.pid !== undefined ? [{ p: b.pid }] : b.t === 'tbl' ? [{ tid: b.tid, item: b.item }] : [])),
    gone: pidsOf(before).filter((pid) => !kept.has(pid)),
    ...(moved ? { moved } : {}), ...(into.length ? { into } : {}),
  }
}

export class Holds {
  private links = new Set<TextHeld>()
  private drafts = new Set<CommentRange>()
  /** a session is making changes in the document: what is held goes with what it says of them, and is looked at when all are made */
  private away = false
  private many = false
  /** those of `drafts` and `links` another text took the place of (`takesOut`), until they are looked at */
  private taken = new Set<TextHeld>()
  /** the places of what is held in a paragraph as it was before an edit: an undo puts back that very one, and they are there again */
  private stood = new WeakMap<Paragraph, Map<TextHeld, Map<End, number>>>()
  /** a link is asked for text that is gone */
  onLinkGone?: (h: TextHeld) => void
  /** the drafts have to be asked for again: a session went through */
  onDrafts?: () => void

  constructor(
    private ed: DocxEditor,
    private blocks: () => Block[],
  ) {}

  // ---------------------------------------------------------------- what is held

  /** holds the selection for a link that is asked for, until `drop`; undefined: a place no link can be put */
  link(sel: Sel): TextHeld | undefined {
    const { pa, o } = sel.a
    const over = collapsed(sel) ? linkSpan((this.ed.para(pa)?.runs ?? []) as RRun[], o) : null
    const text = over ? { a: { pa, o: over[0] }, f: { pa, o: over[1] } } : collapsed(sel) ? undefined : sel
    const caret = collapsed(sel) ? this.place(sel.f) : undefined
    const held = text ? this.range(text) : caret && { said: '', pids: [caret.pid] }
    if (!held) return undefined
    if (caret) held.caret = caret
    this.links.add(held)
    return held
  }

  drop(h: TextHeld) {
    this.links.delete(h)
  }

  /** the text selected; undefined where it is in no paragraph that can be edited */
  range(sel: Sel): TextHeld | undefined {
    const back = this.order(sel.a, sel.f) > 0
    const at = back ? { a: sel.f, f: sel.a } : sel
    const of = this.textAt(at)
    return of && { ...of, ...(back ? { back } : {}) }
  }

  /** the text in `sel`, without the paragraphs at its ends nothing is selected of (a triple click ends at the start of the next) */
  private textAt(sel: Sel): Pick<TextHeld, 'said' | 'pids'> & { text: [Place, Place] } | undefined {
    let { a, f } = sel
    const pas = this.ed.heldParas(sel).pas
    const ps = pas.flatMap((pa) => this.ed.para(pa) ?? [])
    let [i, j] = [0, ps.length - 1]
    const len = (p: Paragraph) => plen(p.runs as RRun[])
    // (not a part of one a page break cuts: the break is selected)
    for (; j > 0 && !f.o && ps[j].pid !== ps[j - 1].pid; j--) f = { pa: pas[j - 1], o: len(ps[j - 1]) }
    for (; i < j && a.o === len(ps[i]) && ps[i].pid !== ps[i + 1].pid; i++) a = { pa: pas[i + 1], o: 0 }
    const [from, to] = [this.place(a), this.place(f)]
    if (!from || !to) return undefined
    const its = ps.slice(i, j + 1)
    const said = its.map((p, n) => textOf(p).slice(n ? 0 : a.o, n < its.length - 1 ? undefined : f.o)).join('\n')
    return { text: [from, to], said, pids: [...new Set(its.flatMap((p) => p.pid ?? []))] }
  }

  /** the drafts there are now, which are held (what `DocxEditor.commentRange` gave); no others */
  keep(drafts: CommentRange[]) {
    const had = this.drafts
    this.drafts = new Set(drafts.filter((h) => !h.gone))
    // (one held by the editor of another view until now)
    if (!this.away) for (const h of this.drafts) if (!had.has(h)) this.look(h)
  }

  /** the text that is held, where it is now (a caret: that); null when it is gone */
  at(h: TextHeld): Sel | null {
    if (h.gone) return null
    if (!h.text) return h.caret ? this.caret(h) : null
    return this.span(h) ?? null
  }

  /** the selection it was asked with: the caret, or the text as it was selected */
  selOf(h: TextHeld): Sel | null {
    const caret = h.caret && !h.gone ? this.caret(h) : null
    if (caret) return caret
    const at = this.at(h)
    return at && h.back ? { a: at.f, f: at.a } : at
  }

  // ---------------------------------------------------------------- changes

  /** a change made in the editor (what a session makes it tells itself, see `past`) */
  made(c: DocxCommit) {
    if (this.away || !(this.links.size + this.drafts.size)) return
    const [before, next] = [parasOf(c.before), parasOf(c.next)]
    const pids = new Set(before.map((p) => p.pid))
    // (or an end of it was in one that comes back)
    const goes = (h: TextHeld) => c.kind === 'blocks' || endsOf(h).some(([, d]) => pids.has(d.pid)) || next.some((p) => this.stood.get(p)?.has(h))
    const its = this.all().filter(goes)
    if (its.length) {
      this.note(its, before)
      this.go(its, toldOf(c, this.blocks()))
      const were = new Set(before)
      this.back(its, next.filter((p) => !were.has(p)))
    }
    if (!this.many) for (const h of this.all()) if (its.includes(h) || h.pids.some((pid) => pids.has(pid))) this.look(h)
  }

  /** many changes are about to be made, until what it returns is called: what is held is looked at once, after them */
  batch(): () => void {
    this.many = true
    return () => {
      this.many = false
      if (!this.away) for (const h of this.all()) this.look(h)
    }
  }

  private note(some: TextHeld[], before: Paragraph[]) {
    for (const h of some)
      for (const [end, d] of endsOf(h)) {
        const [p, more] = before.filter((x) => x.pid === d.pid && textOf(x) === d.text)
        if (!p || more) continue
        const of = this.stood.get(p) ?? new Map<TextHeld, Map<End, number>>()
        this.stood.set(p, of.set(h, (of.get(h) ?? new Map<End, number>()).set(end, d.o)))
      }
  }

  private back(some: TextHeld[], next: Paragraph[]) {
    for (const p of next) {
      const of = this.stood.get(p)
      const its = of && some.filter((h) => of.has(h))
      if (!its?.length) continue
      const parts = partsAt(this.blocks(), p.pid!).map((l) => l.p)
      const k = parts.indexOf(p)
      if (k < 0) continue
      for (const h of its)
        for (const [end, o] of of!.get(h)!) {
          const d = placeIn(parts, k, o)
          if (end === 'caret') h.caret = d
          else h.text![end] = d
        }
    }
  }

  /** a session is about to change the document */
  begin() {
    this.away = true
  }

  /** an operation it makes, as the document is that it finds */
  past(op: DocxOp) {
    this.go(this.all(), op)
  }

  settled() {
    this.away = false
    const all = this.all()
    for (const h of all) this.look(h)
    if (all.length) this.onDrafts?.()
  }

  private all(): TextHeld[] {
    return [...this.links, ...this.drafts]
  }

  private go(some: TextHeld[], op: DocxOp) {
    for (const h of some)
      try {
        if (h.text) {
          if (takesOut(...h.text, h.pids, op)) this.taken.add(h)
          h.text = rangePast(...h.text, h.pids, op)
        }
        if (h.caret) h.caret = caretPast(h.caret, op)
      } catch {
        // (not an operation a client makes: the session says so when it is applied)
      }
  }

  /** what became of `h`, which its places went with */
  private look(h: TextHeld) {
    const taken = this.taken.delete(h)
    const caret = h.caret && this.now(h.caret)
    if (!h.text) {
      if (caret) h.caret = this.place(caret)
      else this.end(h)
      return
    }
    const at = this.span(h)
    const now = at && this.textAt(at)
    const left = now?.said ?? ''
    const quote = 'quote' in h ? quoteOf(left) : undefined
    if (!now || taken || !left.replaceAll('\n', '') || quote === '') return this.end(h)
    Object.assign(h, now)
    if (h.caret) h.caret = (caret && this.place(caret)) ?? h.text[1]
    if (quote !== undefined) (h as CommentRange).quote = quote
  }

  private end(h: TextHeld) {
    h.gone = true
    this.drafts.delete(h as CommentRange)
    if (this.links.delete(h)) this.onLinkGone?.(h)
  }

  // ---------------------------------------------------------------- places

  private place(pos: Pos): Place | undefined {
    const p = this.ed.para(pos.pa)
    if (!p || p.pid === undefined) return undefined
    const parts = partsAt(this.blocks(), p.pid)
    return placeIn(parts.map((l) => l.p), Math.max(0, parts.findIndex((l) => l.pa === pos.pa)), pos.o)
  }

  /** a place in the document as it is; undefined: its paragraph is gone */
  private now(d: Place): Pos | undefined {
    const parts = partsAt(this.blocks(), d.pid)
    const l = parts[d.k] ?? parts[0]
    if (!l) return undefined
    const now = textOf(l.p)
    return { pa: l.pa, o: Math.min(mapByDiff(d.o, d.text, now), now.length) }
  }

  private caret(h: TextHeld): Sel | null {
    const at = this.now(h.caret!)
    return at ? { a: at, f: at } : null
  }

  private span(h: TextHeld): Sel | undefined {
    let [a, f] = h.text!.map((d) => this.now(d))
    if (!a || !f) {
      // (a paragraph at an end was deleted: the text is what is left between)
      const of = new Set(h.pids)
      const left = partsIn(this.blocks(), (pid) => of.has(pid))
      const last = left[left.length - 1]
      if (!last) return undefined
      a ??= { pa: left[0].pa, o: 0 }
      f ??= { pa: last.pa, o: plen(last.p.runs as RRun[]) }
    }
    return this.order(a, f) < 0 ? { a, f } : undefined
  }

  private order(a: Pos, f: Pos): number {
    return this.ed.cmp(a.pa, f.pa) || a.o - f.o
  }
}

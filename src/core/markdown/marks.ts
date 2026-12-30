/**
 * What the marks of the runs stand for (see `Run.mk`): which constructs of the file the text of a unit still shows, and
 * where. A construct is found by its mark, never by what it looks like: two of the same words, address or title are
 * told apart, and text that only looks like one is text.
 */
import { cleanAddress, cleanAlt } from '../docx/away'
import { safeHref } from '../url'
import { CODE, type Run, type Unit } from './held'
import { titleIn } from './titles'
import type { Construct } from './tree'

/** the constructs of a reading, by their `id` */
export type Table = Map<string, Construct>

export const isLink = (c: Construct) => c.kind === 'link' || c.kind === 'reference'

export const idsOf = (r: Run): string[] => (r.mk ? r.mk.split(' ') : [])

/**
 * The construct a mark names. What is pasted gets marks of its own (`id~paste`), so that two copies of one construct
 * that touch are two: they name the same one.
 */
export const constructOf = (table: Table, id: string): Construct | undefined => table.get(id.split('~', 1)[0])

/** the words the view shows for a construct as written */
const wordsOf = (c: Construct) => spoken(c.shown)

/**
 * Where a construct stands in the text that carries its mark: at its start, else at its end, else inside (-1: its words
 * are not there). Once: the rest is text typed against it.
 */
export function placeIn(text: string, words: string): number {
  if (!words) return -1
  if (text.startsWith(words)) return 0
  return text.endsWith(words) ? text.length - words.length : text.indexOf(words)
}

export const runLists = (u: Unit): Run[][] => (u.k === 'text' ? [u.runs] : u.k === 'table' ? u.rows.flat() : [])

export interface Resolved<U> {
  /** the unit as given */
  from: U
  /** the unit, its runs carrying what is to be written as it was (`raw`, `link`) */
  unit: U
  /** the constructs written for it, each as often as it is */
  shown: Construct[]
  /** those whose words were edited in place */
  altered: Construct[]
  /** text with the mark of a construct that does not show all of it: what was cut in two */
  pieces: { c: Construct; text: string }[]
}

/** as a construct's words are shown: a line's end is a space */
const spoken = (s: string) => s.replace(/[\n\u2028]/g, ' ')

/** how many characters two words share at their start and at their end */
function sharedEnds(was: string, now: string): number {
  const n = Math.min(was.length, now.length)
  let head = 0
  while (head < n && was[head] === now[head]) head++
  let tail = 0
  while (tail < n - head && was[was.length - 1 - tail] === now[now.length - 1 - tail]) tail++
  return head + tail
}

/** whether `now` is `was` with a change inside */
const changedInside = (was: string, now: string) => now.length > 1 && was[0] === now[0] && was.at(-1) === now.at(-1) && sharedEnds(was, now) * 2 >= was.length

function resolveRuns(runs: Run[], table: Table, out: Omit<Resolved<unknown>, 'unit' | 'from'>): Run[] {
  if (!runs.some((r) => r.mk)) return runs
  // the text, and for each mark the stretches it is on
  let text = ''
  const at: Run[] = []
  const stretches = new Map<string, [number, number][]>()
  for (const r of runs) {
    const n = r.math || r.pic !== undefined ? 1 : r.t.length
    const from = text.length
    text += r.math || r.pic !== undefined ? '\uFFFC' : r.t
    for (let k = 0; k < n; k++) at.push(r)
    for (const id of idsOf(r)) {
      const c = constructOf(table, id)
      // (code shows what it holds: nothing is written into it; a link is a link only with its address)
      if (!c || (isLink(c) ? safeHref(c.target) !== r.href || !titledAs(r, c) : r.m & CODE || r.pic !== undefined)) continue
      const list = stretches.get(id) ?? stretches.set(id, []).get(id)!
      const last = list[list.length - 1]
      if (last && last[1] === from) last[1] = from + n
      else list.push([from, from + n])
    }
  }
  /** each place a construct stands whole, the largest first: what is inside another is written by it */
  const places: { from: number; to: number; c: Construct }[] = []
  const linked: (Construct | undefined)[] = []
  for (const [id, list] of stretches) {
    const c = constructOf(table, id)!
    let end = -1
    for (const [from, to] of list) {
      if (isLink(c)) {
        if (!c.bare) {
          // (a formula or a footnote's mark in its text has no link here: the text on both sides is still one)
          if (end < 0 || at.slice(end, from).some((r) => !r.math && !r.note)) out.shown.push(c)
          else for (let k = end; k < from; k++) linked[k] = c
          end = to
          for (let k = from; k < to; k++) linked[k] = c
        }
        continue
      }
      // (a footnote's mark is written as it reads: its label may have other letters than the definition's)
      if (at[from].note) {
        places.push({ from, to, c: { ...c, lit: text.slice(from, to) } })
        continue
      }
      const words = wordsOf(c)
      const here = spoken(text.slice(from, to))
      const p = placeIn(here, words)
      if (p >= 0) places.push({ from: from + p, to: from + p + words.length, c })
      else if (!words) continue
      else if (changedInside(words, here)) out.altered.push(c)
      else out.pieces.push({ c, text: here })
    }
  }
  for (const p of places) out.shown.push(p.c)
  /** the pictures that are those of the file their mark names: written as it has them */
  const pictured = new Map<Run, Construct>()
  for (const r of runs) {
    if (r.at === undefined) continue
    const c = idsOf(r).map((id) => constructOf(table, id)).find((c) => c?.kind === 'picture' && cleanAddress(c.target ?? '') === r.at && c.alt === (r.alt ?? '') && titledAs(r, c))
    if (c) pictured.set(r, c), out.shown.push(c)
  }
  places.sort((a, b) => b.c.lit.length - a.c.lit.length)
  const taken: ({ from: number; to: number; c: Construct } | undefined)[] = []
  for (const p of places) {
    let free = true
    for (let k = p.from; k < p.to; k++) free &&= !taken[k]
    if (free) for (let k = p.from; k < p.to; k++) taken[k] = p
  }
  if (!places.length && !linked.some(Boolean) && !pictured.size) return runs
  const next: Run[] = []
  let k = 0
  for (const r of runs) {
    if (r.math || r.pic !== undefined) {
      const c = pictured.get(r)
      next.push(c || linked[k] ? { ...r, ...(c ? { raw: c.lit } : {}), ...(linked[k] ? { link: linked[k] } : {}) } : r)
      k++
      continue
    }
    for (let i = 0; i < r.t.length; ) {
      const p = taken[k]
      const link = linked[k]
      if (p) {
        // (one piece, written once, from its first character)
        if (p.from === k) {
          const t = text.slice(p.from, p.to)
          next.push({ ...r, t, raw: p.c.lit, ...(link ? { link } : {}) })
        }
        const step = Math.min(r.t.length - i, p.to - k)
        i += step
        k += step
        continue
      }
      let j = i + 1
      let q = k + 1
      while (j < r.t.length && !taken[q] && linked[q] === link) {
        j++
        q++
      }
      next.push({ ...r, t: r.t.slice(i, j), ...(link ? { link } : {}) })
      k = q
      i = j
    }
  }
  return next
}

export function resolve<U extends Unit>(u: U, table: Table): Resolved<U> {
  const out: Resolved<U> = { from: u, unit: u, shown: [], altered: [], pieces: [] }
  const of = (runs: Run[]) => resolveRuns(runs, table, out)
  out.unit = (u.k === 'text' ? { ...u, runs: of(u.runs) } : u.k === 'table' ? { ...u, rows: u.rows.map((r) => r.map(of)) } : u) as U
  return out
}

/** whether the title a run was copied with, if it was with one, is that of the construct: another file may have one written alike */
function titledAs(r: Run, c: Construct): boolean {
  const kind = c.kind === 'picture' ? 'p' : 'l'
  const came = titleIn(r.mk, kind, kind === 'p' ? r.at : r.href)
  return !came || came === cleanAlt(c.title ?? '')
}

/**
 * The title a link ('l') or a picture ('p') of a unit has to have where it is written: the one it was copied with, else
 * that of the construct of this file it is (a part of it, or its text edited). '': none. Undefined: nothing says it, as
 * of what was typed into a link, which is of the link around it.
 */
export function titleOf(r: Run, table: Table, kind: 'l' | 'p' = 'l'): string | undefined {
  const address = kind === 'p' ? r.at : r.href
  if (address === undefined || !r.mk) return undefined
  const came = titleIn(r.mk, kind, address)
  if (came) return came
  for (const id of idsOf(r)) {
    const c = constructOf(table, id)
    if (c && (kind === 'p' ? c.kind === 'picture' && cleanAddress(c.target ?? '') === address : isLink(c) && safeHref(c.target) === address)) return cleanAlt(c.title ?? '')
  }
  return ''
}

const NOTE_ONLY = /^\[\^[^\]\s]+\]$/

/** where each construct written as it was stands: what two readings must have at the same place */
export function placesOf(u: Unit): string[] {
  const out: string[] = []
  runLists(u).forEach((runs, list) => {
    let at = 0
    for (const r of runs) {
      // (whether a `[^label]` is a footnote's mark is said by its run, however it is written)
      if (r.raw !== undefined && !NOTE_ONLY.test(r.raw)) out.push(`${list}:${at}:${r.raw.replace(/\s+/g, ' ')}`)
      at += r.math || r.pic !== undefined ? 1 : r.t.length
    }
  })
  return out
}

/**
 * The numbers of footnotes and endnotes as sections and pages set them (#774): the format, first number and restart of
 * `w:footnotePr` / `w:endnotePr`, of a section over those of the settings. Numbers of a page restart are known only
 * when the pages are made, so these are worked out over the document by who shows it (the PDF layout, the view, the
 * downloads) and written nowhere. A note with a mark of its own has no number and counts for none.
 */
import { formatNumber } from './numbering'
import { mapParagraphs } from './page-values'
import { noteKey, type Block, type DocxMeta, type Inline, type NotePr, type NoteRef, type Paragraph, type SectExtra } from './types'

export interface NoteNumbers {
  /** what each reference shows, by `noteKey` */
  labels: Map<string, string>
  /** the note (by `noteKey`) a bookmark is around: what a `NOTEREF` of it shows */
  marked: Map<string, string>
  /** of the notes numbered on each page: the marks one of them may come to show (see `room` of `numbered`) */
  paged: Map<string, readonly string[]>
}

/** more notes than one page holds */
const ON_A_PAGE = 100

/** what a note's mark can look like: a result that is something else was typed over, and is left as it is */
const MARK = /^(\d{1,7}|[ivxlcdm]{1,15}|[a-z]{1,3}|[*†‡§]{1,6})$/i

const NOTEREF = /^\s*NOTEREF\s+"?([^"\s\\]+)"?/i
/** (one that says "above" or "below" shows more than the number) */
const noteRefOf = (r: Inline): string | undefined => ((r.t === 'text' || r.t === 'ref') && r.fld && !/\\p\b/i.test(r.fld) ? NOTEREF.exec(r.fld)?.[1] : undefined)

/**
 * The numbers of the notes `blocks` refer to, in the order of the references; undefined: they are as the file was read
 * (nothing is set by sections or pages, and no cross-reference shows one). `page`: the page a reference stands on.
 */
export function noteNumbers(
  blocks: Block[],
  sections: readonly { end: number; sx?: SectExtra }[],
  settings: DocxMeta['notePr'],
  page?: (key: string, block: number, row: number, p: Paragraph, offset: number) => number | undefined,
): NoteNumbers | undefined {
  const labels = new Map<string, string>()
  const marked = new Map<string, string>()
  const paged = new Map<string, readonly string[]>()
  const looks = new Map<string, string[]>()
  let used = sections.some((s) => s.sx?.footnotePr || s.sx?.endnotePr) || !!(settings?.foot?.restart || settings?.end?.restart)
  /** notes numbered so far: all of them, those of the section, those of each page */
  const count = { foot: { all: 0, sec: 0, at: 0 }, end: { all: 0, sec: 0, at: 0 } }
  const pages = new Map<number, number>()
  let s = 0
  const paragraph = (p: Paragraph, block: number, row: number, depth: number) => {
    let offset = 0
    const bm = p.bm?.map((name, k) => [p.bmAt?.[k] ?? 0, name] as const).sort((a, b) => a[0] - b[0])
    let waiting: string[] = []
    let next = 0
    p.runs.forEach((r, i) => {
      while (bm && next < bm.length && bm[next][0] <= i) waiting.push(bm[next++][1])
      if (noteRefOf(r)) used = true
      if (r.t === 'box' && depth < 12) for (const b of r.blocks) walk(b, block, row, depth + 1)
      if (r.t === 'ref' && r.note) {
        const key = noteKey(r.note)
        for (const name of waiting) marked.set(name, key)
        waiting = []
        if (!labels.has(key)) {
          const kind: NoteRef[0] = r.note[0]
          if (r.own !== undefined) labels.set(key, r.own)
          else {
            const tag = kind === 'foot' ? 'footnotePr' : 'endnotePr'
            const pr: NotePr = { fmt: kind === 'foot' ? 'decimal' : 'lowerRoman', start: 1, ...settings?.[kind], ...sections[s]?.sx?.[tag] }
            const c = count[kind]
            if (c.at !== s) (c.sec = 0), (c.at = s)
            let before = pr.restart === 'eachSect' ? c.sec : c.all
            const on = pr.restart === 'eachPage' && kind === 'foot' ? page?.(key, block, row, p, offset) : undefined
            if (pr.restart === 'eachPage' && kind === 'foot') {
              const id = `${pr.start} ${pr.fmt}`
              let all = looks.get(id)
              if (!all) looks.set(id, (all = Array.from({ length: ON_A_PAGE }, (_, k) => formatNumber(pr.start! + k, pr.fmt!))))
              paged.set(key, all)
            }
            if (on !== undefined) {
              before = pages.get(on) ?? 0
              pages.set(on, before + 1)
            }
            labels.set(key, formatNumber(pr.start! + before, pr.fmt!))
            c.all++
            c.sec++
          }
        }
      }
      offset += r.t === 'text' ? r.text.length : 1
    })
  }
  const walk = (b: Block, block: number, row: number, depth: number) => {
    if (b.t === 'p') paragraph(b, block, row, depth)
    else if (b.t === 'tbl' && depth < 12) b.rows.forEach((r, ri) => r.cells.forEach((c) => c.blocks.forEach((x) => walk(x, block, depth ? row : ri, depth + 1))))
  }
  blocks.forEach((b, i) => {
    while (s < sections.length - 1 && sections[s].end < i) s++
    walk(b, i, 0, 0)
  })
  return used ? { labels, marked, paged } : undefined
}

/**
 * `blocks` showing those numbers, the same list where they do already. A `NOTEREF` whose result is one object shows its
 * note's number; one whose result is text, which can be typed in, only where that is one run that looks like a mark and
 * the number is as long (the view keeps the offsets of its text). The PDF layout and the downloads go by the same rule,
 * so that they hold what the page shows. `room`: each mark of a page restart carries what it may come to show, and the
 * layout gives it the width of the widest. `copied`: told of each paragraph made.
 */
export function numbered(blocks: Block[], n: NoteNumbers, { room = false, copied }: { room?: boolean; copied?: (now: Paragraph, was: Paragraph) => void } = {}): Block[] {
  return mapParagraphs(blocks, (p, was) => {
    let changed = false
    const keyOf = (r: Inline) => `${(r as { fn?: number }).fn}\0${(r as { fld?: string }).fld}`
    const inRuns = new Map<string, number>()
    for (const r of p.runs) if (r.t === 'text' && noteRefOf(r)) inRuns.set(keyOf(r), (inRuns.get(keyOf(r)) ?? 0) + 1)
    const runs = p.runs.map((r): Inline => {
      let key: string | undefined
      if (r.t === 'ref' && r.note && r.own === undefined) key = noteKey(r.note)
      else {
        const name = noteRefOf(r)
        if (name !== undefined) key = n.marked.get(name)
      }
      const label = key === undefined ? undefined : n.labels.get(key)
      if (label === undefined || (r.t !== 'ref' && r.t !== 'text')) return r
      if (r.t === 'text' && (inRuns.get(keyOf(r)) !== 1 || r.text.length !== label.length || !MARK.test(r.text))) return r
      const hold = room ? n.paged.get(key!) : undefined
      if (label === r.text && !hold) return r
      changed = true
      return { ...r, text: label, ...(hold ? { hold } : {}) }
    })
    const now = changed ? { ...p, runs } : p
    if (now !== was) copied?.(now, was)
    return now
  })
}

/** the notes of one kind, the number their own mark shows as `n` has it */
export function numberedNotes(notes: Map<string, Block[]>, kind: NoteRef[0], n: NoteNumbers, room = false): Map<string, Block[]> {
  const out = new Map<string, Block[]>()
  for (const [id, blocks] of notes) {
    const label = n.labels.get(noteKey([kind, id]))
    const hold = room ? n.paged.get(noteKey([kind, id])) : undefined
    out.set(
      id,
      mapParagraphs(numbered(blocks, n, { room }), (p) =>
        label !== undefined && p.runs.some((r) => r.t === 'text' && r.nm && (r.text !== label || hold))
          ? { ...p, runs: p.runs.map((r) => (r.t === 'text' && r.nm ? { ...r, text: label, ...(hold ? { hold } : {}) } : r)) }
          : p,
      ),
    )
  }
  return out
}

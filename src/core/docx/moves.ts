/**
 * Tracked moves (ECMA-376 Part 1, 17.13.5.21–28). The two halves of a move are each delimited by a range,
 * `w:moveFromRangeStart` … `w:moveFromRangeEnd` (the two paired by `w:id`), and the source and destination ranges are
 * paired by their `w:name`. A range may begin in one paragraph and end in another, or between paragraphs, so the name
 * is nothing a run or a paragraph says of itself: it is read here from the XML of the whole body.
 */

type Dir = 'From' | 'To'

/** a `w:moveFrom` / `w:moveTo` element: a change of runs, or of a paragraph mark */
interface Change {
  dir: Dir
  id: string
  /** where its start and end tag are (one tag where it is empty) */
  open: [number, number]
  close?: [number, number]
  /** the innermost range of its direction it is in (ranges that overlap are linked: see `links`) */
  range?: Range
  /** the mark of a paragraph */
  mark?: true
  /** of a mark: where its paragraph starts and ends */
  para?: [number, number]
}

interface Range {
  dir: Dir
  id: string
  name: string
  start?: [number, number]
  end?: [number, number]
  holds: boolean
  closed?: true
}

// (a comment, CDATA section or processing instruction is passed over whole, as in the writer's `inTags`)
const TAGS = () => /<!--[^]*?-->|<!\[CDATA\[[^]*?\]\]>|<\?[^]*?\?>|<(\/)?(?:[\w.-]+:)?(moveFromRangeStart|moveFromRangeEnd|moveToRangeStart|moveToRangeEnd|moveFrom|moveTo|pPr|p)(?![\w.:-])((?:"[^"]*"|'[^']*'|[^"'>])*?)(\/)?>/g

const attr = (attrs: string, name: string) => {
  const m = new RegExp(`\\s(?:[\\w.-]+:)?${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(attrs)
  return m ? (m[1] ?? m[2]) : undefined
}

/**
 * The move ranges of `xml` (by direction and id), the change elements, each with the range it is in, and the names of
 * ranges that one change is in together. In time that grows with the length of `xml`, however many ranges are open.
 */
function scan(xml: string): { ranges: Map<string, Range>; changes: Change[]; links: [string, string][] } {
  const ranges = new Map<string, Range>()
  const changes: Change[] = []
  const links: [string, string][] = []
  /** by direction: the ranges begun, those closed taken off once they are on top; those that hold nothing yet; how many of
   * those that hold something are open still, and the name of one of them (all of those are linked) */
  const state = () => ({ open: [] as Range[], empty: [] as Range[], held: 0, name: '' })
  const dirs = { From: state(), To: state() }
  /** the change elements not closed yet */
  const within: Change[] = []
  /** of each paragraph being read, the changes of its mark: the mark is at its end, its properties at its start */
  const paras: { at: number; marks: Change[] }[] = []
  let props = 0
  const put = (c: Change) => {
    const d = dirs[c.dir]
    while (d.open[d.open.length - 1]?.closed) d.open.pop()
    const top = d.open[d.open.length - 1]
    if (!top) return
    c.range = top
    if (!d.held) d.name = ''
    for (const r of d.empty)
      if (!r.closed) {
        r.holds = true
        d.held++
        if (d.name) links.push([d.name, r.name])
        else d.name = r.name
      }
    d.empty.length = 0
  }
  for (const m of xml.matchAll(TAGS())) {
    const [all, closing, tag, attrs, empty] = m
    if (!tag) continue
    const at: [number, number] = [m.index, all.length]
    if (tag === 'p') {
      if (closing) {
        const q = paras.pop()
        for (const c of q?.marks ?? []) {
          c.para = [q!.at, at[0] + at[1]]
          put(c)
        }
      } else if (!empty) paras.push({ at: at[0], marks: [] })
    } else if (tag === 'pPr') {
      if (closing) props--
      else if (!empty) props++
    } else if (tag === 'moveFrom' || tag === 'moveTo') {
      const dir: Dir = tag === 'moveFrom' ? 'From' : 'To'
      if (closing) {
        const c = within.pop()
        if (c) c.close = at
        continue
      }
      // (DrawingML's a:moveTo, a point of a path, has no id)
      const id = attr(attrs, 'id')
      if (id === undefined) {
        if (!empty) within.push({ dir, id: '', open: at })
        continue
      }
      const c: Change = { dir, id, open: at, ...(props && paras.length ? { mark: true as const } : {}) }
      changes.push(c)
      if (!empty) within.push(c)
      if (c.mark) paras[paras.length - 1].marks.push(c)
      else put(c)
    } else {
      const dir: Dir = tag.startsWith('moveFrom') ? 'From' : 'To'
      const id = attr(attrs, 'id')
      if (id === undefined || closing) continue
      const key = `${dir} ${id}`
      let r = ranges.get(key)
      if (!r) ranges.set(key, (r = { dir, id, name: '', holds: false }))
      if (tag.endsWith('Start')) {
        if (r.start) continue
        r.start = at
        r.name = attr(attrs, 'name') ?? ''
        if (r.closed) continue
        dirs[dir].open.push(r)
        dirs[dir].empty.push(r)
      } else {
        r.end ??= at
        if (r.start && !r.closed && r.holds) dirs[dir].held--
        r.closed = true
      }
    }
  }
  return { ranges, changes, links }
}

const whole = (r: Range | undefined): boolean => !!r?.start && !!r.end && r.holds

/** the names that have a range with something in it at both ends of the move */
function paired(ranges: Map<string, Range>): Set<string> {
  const [from, to] = (['From', 'To'] as const).map((dir) => new Set([...ranges.values()].filter((r) => r.dir === dir && whole(r)).map((r) => r.name)))
  return new Set([...from].filter((n) => n && to.has(n)))
}

export const hasMoves = (xml: string): boolean => xml.includes('RangeStart') && /<(?:[\w.-]+:)?move(?:From|To)RangeStart\s/.test(xml)

/** what names a change in a mark of the model: see `TrackMark` */
export const moveKey = (k: 'ins' | 'del', id: string | undefined): string => `${k} ${id}`

/** see `DocxMeta.moves` and `moveTexts` */
export interface Moves {
  moves: Record<string, string>
  moveTexts: string[]
}

/**
 * Which move each change element of `xml`, the body of the file, is a half of (by `moveKey`): only of moves with both
 * halves. Names that one change belongs to are one move, and so are ranges that share a name: reviewing more than was
 * meant keeps every text once, reviewing half of it does not. `moveTexts`: those of them that hold text or are a
 * paragraph mark, which the model of the document has to show for the move to be reviewed.
 */
export function moveGroups(xml: string): Moves | undefined {
  const { ranges, changes, links } = scan(xml)
  const both = paired(ranges)
  const up = new Map<string, string>()
  const root = (n: string): string => {
    const u = up.get(n)
    if (u === undefined) return n
    const r = root(u)
    up.set(n, r)
    return r
  }
  const join = (a: string, b: string) => {
    if (root(a) !== root(b)) up.set(root(a), root(b))
  }
  for (const [a, b] of links) if (both.has(a) && both.has(b)) join(a, b)
  const of = new Map<string, string>()
  const texts = new Set<string>()
  for (const c of changes) {
    const r = c.range
    if (!r || !whole(r) || !both.has(r.name)) continue
    const key = moveKey(c.dir === 'To' ? 'ins' : 'del', c.id)
    const had = of.get(key)
    if (had === undefined) of.set(key, r.name)
    else join(had, r.name)
    if (c.mark || (c.close && /<(?:[\w.-]+:)?(?:t|delText)(?=[\s>])[^>]*[^/>]>[^<]|<(?:[\w.-]+:)?(?:t|delText)>[^<]/.test(xml.slice(c.open[0], c.close[0])))) texts.add(key)
  }
  return of.size ? { moves: Object.fromEntries([...of].map(([key, name]) => [key, root(name)])), moveTexts: [...texts] } : undefined
}

/**
 * `xml` with each range of `file` as long as what was in it: editing can split a moved run (Enter in it), and what is
 * split off has the id of the change it was in, but stands after the end of the range, or before its start. A moved
 * paragraph mark that went to a later paragraph takes the end of the range behind that paragraph.
 */
function stretch(file: string, xml: string): string {
  // (an id the writer could not keep, as of the second part, says which it was: `tc:…:id`, see `changeId`)
  const key = (c: Change) => `${c.dir} ${c.id.replace(/^tc:\d+:/, '')}${c.mark ? ' mark' : ''}`
  const of = new Map<string, string>()
  const read = scan(file)
  for (const c of read.changes) if (whole(c.range)) of.set(key(c), `${c.dir} ${c.range!.id}`)
  const { ranges, changes } = scan(xml)
  /** by range: from where to where its pieces are */
  const span = new Map<Range, [number, number]>()
  for (const c of changes) {
    const r = ranges.get(of.get(key(c)) ?? '')
    if (!r?.start || !r.end) continue
    let s = span.get(r)
    if (!s) span.set(r, (s = [Infinity, 0]))
    const last = c.close ?? c.open
    if (!c.mark) s[0] = Math.min(s[0], c.open[0])
    // (a mark is in the range that ends in its paragraph, wherever there)
    if (!c.mark) s[1] = Math.max(s[1], last[0] + last[1])
    else if (c.para && r.end[0] < c.para[0]) s[1] = Math.max(s[1], c.para[1])
  }
  const edits: [at: number, length: number, text: string][] = []
  for (const [r, [from, to]] of span) {
    const start = r.start!
    const end = r.end!
    if (from < start[0]) edits.push([...start, ''], [from, 0, xml.slice(start[0], start[0] + start[1])])
    if (to > end[0]) edits.push([...end, ''], [to, 0, xml.slice(end[0], end[0] + end[1])])
  }
  return splice(xml, edits)
}

/** `xml` with each `[at, length, text]` made */
function splice(xml: string, edits: [at: number, length: number, text: string][]): string {
  if (!edits.length) return xml
  let out = ''
  let at = 0
  for (const [from, length, text] of edits.sort((a, b) => a[0] - b[0] || a[1] - b[1])) {
    out += xml.slice(at, from) + text
    at = from + length
  }
  return out + xml.slice(at)
}

/**
 * `xml`, the body as it is saved, without what editing left of the moves of `file`, the body as it was:
 * - a range that had something in it and has nothing now (the move was accepted or rejected, here or by *Accept all*
 *   in the file itself: this is the one place that takes ranges of the body out), or lost one of its two markers (with a
 *   paragraph that went), is taken out, both its markers;
 * - where one half of a move is gone, what is left is written as a plain deletion or insertion, without its range.
 * What the file itself had broken stays as it was.
 */
export function fixMoves(file: string, xml: string, settled = false): string {
  if (!hasMoves(file)) return xml
  xml = stretch(file, xml)
  const was = scan(file).ranges
  const { ranges, changes } = scan(xml)
  const both = paired(was)
  const still = paired(ranges)
  const gone = new Set<Range>()
  const lone = new Set<Range>()
  for (const [key, r] of ranges) {
    // (`settled`: changes were decided in the file itself, so a range with nothing in it there may be one emptied so)
    if (!whole(was.get(key)) && !(settled && r.start && r.end && !r.holds)) continue
    if (!whole(r)) gone.add(r)
    else if (both.has(r.name) && !still.has(r.name)) lone.add(r)
  }
  const edits: [at: number, length: number, text: string][] = []
  for (const r of [...gone, ...lone]) for (const tag of [r.start, r.end]) if (tag) edits.push([...tag, ''])
  for (const c of changes) {
    if (!c.range || !lone.has(c.range)) continue
    const to = c.dir === 'From' ? 'del' : 'ins'
    for (const tag of [c.open, c.close]) if (tag) edits.push([...tag, xml.slice(tag[0], tag[0] + tag[1]).replace(/^(<\/?(?:[\w.-]+:)?)move(?:From|To)(?![\w.-])/, `$1${to}`)])
    // (the text of a deletion has its own elements; that of a text box in it is its own)
    if (to !== 'del' || !c.close) continue
    let box = 0
    const start = c.open[0] + c.open[1]
    for (const m of xml.slice(start, c.close[0]).matchAll(/<(\/)?(?:[\w.-]+:)?(txbxContent|t|instrText)(?=[\s/>])[^>]*?(\/)?>/g)) {
      if (m[2] === 'txbxContent') box += m[1] ? -1 : m[3] ? 0 : 1
      else if (!box) edits.push([start + m.index, m[0].length, m[0].replace(/^(<\/?(?:[\w.-]+:)?)(t|instrText)/, (_, lead: string, name: string) => lead + (name === 't' ? 'delText' : 'delInstrText'))])
    }
  }
  return splice(xml, edits)
}

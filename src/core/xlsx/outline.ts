/**
 * The outline of a sheet (grouped rows and columns, `outlineLevel` / `collapsed` / `<outlinePr>`): which groups there
 * are and what folding one shows and hides. The one rule for the view, which folds what it shows, and for the editor,
 * which writes it (the sheet operation `outline`).
 */

/** a row (column) of the outline: one with a level, or marked as standing for a collapsed group */
export interface OutlineLine {
  i: number
  level: number
  collapsed: boolean
  hidden: boolean
  /** its height (width) when it is shown */
  px: number
  /** the sheet's filter hides it: folding does not show it */
  filtered?: boolean
}

export interface SheetOutline {
  rows: OutlineLine[]
  cols: OutlineLine[]
  /** the row (column) that stands for a group is the one after it, not the one before (`summaryBelow`, `summaryRight`) */
  below: boolean
  right: boolean
}

export interface OutlineGroup {
  level: number
  /** its first and last row (column) */
  a: number
  b: number
  /** the one that stands for it, where its button is (-1: a group at the start of the sheet that would be stood for before it) */
  at: number
}

/** what folding does: runs of rows (columns) to hide and to show, and which are marked collapsed or no longer */
export interface Fold {
  hide: [number, number][]
  show: [number, number][]
  marks: [number, boolean][]
}

/** the groups: at every level the runs of neighbours of at least that level. `lines` in the sheet's order */
export function groupsOf(lines: readonly OutlineLine[], after: boolean): OutlineGroup[] {
  const out: OutlineGroup[] = []
  const open: number[] = []
  let last = -2
  const close = (level: number) => {
    while (open.length > level) {
      const a = open.pop()!
      out.push({ level: open.length + 1, a, b: last, at: after ? last + 1 : a - 1 })
    }
  }
  for (const l of lines) {
    if (!l.level) continue
    close(l.i === last + 1 ? Math.min(l.level, open.length) : 0)
    while (open.length < l.level) open.push(l.i)
    last = l.i
  }
  close(0)
  return out
}

/** rows (columns) in order, as runs */
function runs(of: number[]): [number, number][] {
  const out: [number, number][] = []
  for (const i of of) {
    const last = out[out.length - 1]
    if (last && last[1] === i - 1) last[1] = i
    else out.push([i, i])
  }
  return out
}

/** folds group `g` shut, or opens it: the groups in it that are collapsed stay so */
export function foldGroup(lines: readonly OutlineLine[], groups: readonly OutlineGroup[], g: OutlineGroup, open: boolean): Fold {
  const marks: [number, boolean][] = g.at < 0 ? [] : [[g.at, !open]]
  if (!open) return { hide: [[g.a, g.b]], show: [], marks }
  const marked = new Set(lines.filter((l) => l.collapsed).map((l) => l.i))
  const shut = groups.filter((x) => x.level > g.level && x.a >= g.a && x.b <= g.b && x.at !== g.at && marked.has(x.at))
  // (one walk over the shut groups in the order they start: a large sheet has one every few rows)
  const show: [number, number][] = []
  let from = g.a
  for (const x of shut.sort((p, q) => p.a - q.a)) {
    if (x.a > from) show.push([from, x.a - 1])
    from = Math.max(from, x.b + 1)
  }
  if (from <= g.b) show.push([from, g.b])
  return { hide: [], show, marks }
}

/**
 * The rows of the groups that are shut: marked collapsed, or with no row showing (what stands behind a `+`). As runs
 * in order and apart; `lines` in order.
 */
export function shutRows(lines: readonly OutlineLine[], groups: readonly OutlineGroup[]): [number, number][] {
  const marked = new Set(lines.filter((l) => l.collapsed).map((l) => l.i))
  const shown = lines.filter((l) => !l.hidden).map((l) => l.i)
  /** whether a row from `a` to `b` shows */
  const open = (a: number, b: number) => {
    let lo = 0
    let hi = shown.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (shown[mid] < a) lo = mid + 1
      else hi = mid
    }
    return shown[lo] <= b
  }
  const out: [number, number][] = []
  for (const g of [...groups].sort((p, q) => p.a - q.a)) {
    if (!marked.has(g.at) && open(g.a, g.b)) continue
    const last = out[out.length - 1]
    if (last && g.a <= last[1] + 1) last[1] = Math.max(last[1], g.b)
    else out.push([g.a, g.b])
  }
  return out
}

/** shows the outline down to `level` (1: every group shut) */
export function foldLevel(lines: readonly OutlineLine[], groups: readonly OutlineGroup[], level: number): Fold {
  const marks = new Map<number, boolean>()
  for (const g of groups) if (g.at >= 0) marks.set(g.at, marks.get(g.at) || g.level >= level)
  return {
    hide: runs(lines.filter((l) => l.level >= level).map((l) => l.i)),
    show: runs(lines.filter((l) => l.level > 0 && l.level < level).map((l) => l.i)),
    marks: [...marks],
  }
}

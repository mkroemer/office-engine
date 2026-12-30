/**
 * The margin of a sheet with grouped rows or columns, as in Excel: beside the row headers and above the column headers a
 * bracket along each group, `+` / `−` at the row (column) that stands for it, and the buttons of the levels in the corner.
 * It is drawn with the headers, so it scrolls, freezes and zooms as they do.
 * For the keyboard its buttons are one tab stop: the arrows, Home and End walk them, Escape goes back to the cells.
 */
import type { Start } from './XlsxView'
import type { CSSProperties, KeyboardEvent, MouseEvent, ReactNode } from 'react'
import { foldGroup, foldLevel, groupsOf, type Fold, type OutlineGroup, type OutlineLine, type SheetOutline } from '../../core/xlsx/outline'
import type { Strings } from '../strings'
import type { Axis } from './axis'

/** the width (height) of one level's lane */
const LANE = 15
const BUTTON = 13

export interface OutlineSide {
  lines: OutlineLine[]
  groups: OutlineGroup[]
  level: Map<number, number>
  /** the groups stood for by a row (column) */
  at: Map<number, OutlineGroup[]>
  levels: number
  /** what the margin takes, px (0: nothing is grouped) */
  size: number
}

function sideOf(lines: OutlineLine[], after: boolean): OutlineSide {
  const groups = groupsOf(lines, after)
  const at = new Map<number, OutlineGroup[]>()
  for (const g of groups) if (g.at >= 0) at.set(g.at, [...(at.get(g.at) ?? []), g])
  const level = new Map(lines.filter((l) => l.level).map((l) => [l.i, l.level]))
  const levels = groups.reduce((m, g) => Math.max(m, g.level), 0)
  return { lines, groups, level, at, levels, size: levels ? (levels + 1) * LANE + 2 : 0 }
}

export const outlineSides = (o: SheetOutline | null | undefined) => ({ rows: sideOf(o?.rows ?? [], o?.below ?? true), cols: sideOf(o?.cols ?? [], o?.right ?? true) })

/** what a button of the margin asks for, of the outline as it is when it is done; undefined: its group is not there any more */
export type FoldAsked = (side: OutlineSide) => Fold | undefined

const quiet = (e: MouseEvent) => {
  // (the margin is not the headers: a click in it selects nothing, and the grid keeps the keyboard)
  e.stopPropagation()
  e.preventDefault()
}

const buttonsBy = (el: Element) => [...el.closest('.de-grid')!.querySelectorAll<HTMLElement>('.de-ol-btn')]

/** the keys of a button of the margin: they are not the grid's */
function walk(e: KeyboardEvent<HTMLButtonElement>) {
  if (e.ctrlKey || e.metaKey || e.altKey) return
  const own = e.key === 'Enter' || e.key === ' ' || e.key === 'Tab'
  const step = e.key === 'ArrowRight' || e.key === 'ArrowDown' ? 1 : e.key === 'ArrowLeft' || e.key === 'ArrowUp' ? -1 : 0
  if (!own && !step && e.key !== 'Home' && e.key !== 'End' && e.key !== 'Escape') return
  e.stopPropagation()
  if (own) return
  e.preventDefault()
  const at = e.currentTarget
  if (e.key === 'Escape') return void at.closest<HTMLElement>('.de-grid')!.focus({ preventScroll: true })
  // (in the order they are seen: down the margin's lanes, the level buttons with them)
  // (a sheet that runs from the right has its margin the other way about)
  const way = at.closest('[data-rtl]') ? -1 : 1
  const all = buttonsBy(at)
    .map((b) => ({ b, box: b.getBoundingClientRect() }))
    .sort((a, b) => a.box.top - b.box.top || way * (a.box.left - b.box.left))
    .map((x) => x.b)
  const along = e.key === 'ArrowLeft' || e.key === 'ArrowRight' ? way * step : step
  const to = e.key === 'Home' ? 0 : e.key === 'End' ? all.length - 1 : (all.indexOf(at) + along + all.length) % all.length
  all[to]?.focus({ preventScroll: true })
}

function Button({ label, open, style, stop, onClick, children }: { label: string; open?: boolean; style: CSSProperties; stop?: boolean; onClick(): void; children: ReactNode }) {
  return (
    <button
      type="button"
      className="de-ol-btn"
      style={style}
      title={label}
      aria-label={label}
      aria-expanded={open}
      tabIndex={stop ? 0 : -1}
      onFocus={(e) => {
        for (const b of buttonsBy(e.currentTarget)) b.tabIndex = b === e.currentTarget ? 0 : -1
      }}
      onKeyDown={walk}
      onMouseDown={quiet}
      onDoubleClick={quiet}
      onClick={onClick}
    >
      {children}
    </button>
  )
}

/** the group `g` of an outline read before, in the one there is now */
function foldAgain(o: OutlineSide, g: OutlineGroup, shut: boolean): Fold | undefined {
  const same = o.groups.find((x) => x.level === g.level && x.a === g.a && x.b === g.b && x.at === g.at)
  return same && foldGroup(o.lines, o.groups, same, shut)
}

/** what of the margin lies beside the rows (above the columns) `from`..`to`, `origin`: the axis position at the region's edge */
export function outlineAlong(side: OutlineSide, dir: 'rows' | 'cols', axis: Axis, from: number, to: number, origin: number, onFold: (f: FoldAsked) => void, str: Strings, start: Start): ReactNode[] {
  if (!side.size) return []
  const rows = dir === 'rows'
  /** a box `across` into the margin and `along` the axis */
  const box = (across: number, along: number, width: number, height: number): CSSProperties => (rows ? { [start]: across, top: along, width, height } : { top: across, [start]: along, height: width, width: height })
  const out: ReactNode[] = [<div key="olm" className={rows ? 'de-ol-margin' : 'de-ol-margin de-ol-above'} style={rows ? { [start]: 0, top: 0, width: side.size, bottom: 0 } : { left: 0, top: 0, height: side.size, right: 0 }} onMouseDown={quiet} />]
  for (const i of axis.shown(from, to)) {
    const size = axis.size(i)
    const start = axis.pos(i) - origin
    for (let l = side.level.get(i) ?? 0; l > 0; l--) out.push(<div key={`ol${l}-${i}`} className={rows ? 'de-ol-line' : 'de-ol-line de-ol-above'} style={box((l - 1) * LANE, start, LANE, size)} />)
    for (const g of side.at.get(i) ?? []) {
      // (open: something of it shows)
      const open = axis.pos(g.b + 1) > axis.pos(g.a)
      out.push(
        <Button key={`olb${g.level}-${i}`} open={open} label={open ? str.xlsx.outlineHide : str.xlsx.outlineShow} style={box((g.level - 1) * LANE + 1, start + Math.max(0, (size - BUTTON) / 2), BUTTON, BUTTON)} onClick={() => onFold((o) => foldAgain(o, g, !open))}>
          {open ? '−' : '+'}
        </Button>,
      )
    }
  }
  return out
}

/** the buttons of the levels, over the margin of their side: `1` shuts every group, the last one opens them all */
export function outlineLevels(side: OutlineSide, dir: 'rows' | 'cols', beside: number, onFold: (f: FoldAsked) => void, str: Strings, first: boolean, start: Start): ReactNode[] {
  if (!side.size) return []
  return Array.from({ length: side.levels + 1 }, (_, n) => (
    <Button
      key={dir + n}
      stop={first && !n}
      label={str.xlsx.outlineLevel(n + 1)}
      style={dir === 'rows' ? { [start]: n * LANE + 1, top: beside, width: BUTTON, height: BUTTON } : { top: n * LANE + 1, [start]: beside, width: BUTTON, height: BUTTON }}
      onClick={() => onFold((o) => foldLevel(o.lines, o.groups, n + 1))}
    >
      {n + 1}
    </Button>
  ))
}

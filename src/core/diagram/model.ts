/** What a diagram source parses to, and its picture. */
import { renderGantt, renderPie, renderTree, type Gantt, type Pie, type TreeNode } from './charts'
import { renderGraph, type Graph, type Rendered } from './graph'
import { renderSequence, type Sequence } from './sequence'
import type { Undrawn } from './undrawn'

export type Model = {
  /** the lines the reader could not take */
  left?: Undrawn
} & (
  | { t: 'graph'; graph: Graph }
  | { t: 'sequence'; seq: Sequence }
  | { t: 'pie'; pie: Pie }
  | { t: 'gantt'; gantt: Gantt }
  | { t: 'tree'; root: TreeNode; title?: string }
)

/** whether there is nothing to draw in it */
const empty = (m: Model) =>
  m.t === 'graph' ? !m.graph.nodes.length : m.t === 'sequence' ? !m.seq.participants.length : m.t === 'pie' ? !m.pie.slices.some((s) => s.value > 0) : m.t === 'gantt' ? !m.gantt.sections.some((s) => s.tasks.length) : false

export function renderModel(m: Model): Rendered {
  const unread = empty(m) ? m.left?.error() : undefined
  if (unread) throw unread
  const out = draw(m)
  return m.left?.under(out) ?? out
}

function draw(m: Model): Rendered {
  switch (m.t) {
    case 'graph':
      return renderGraph(m.graph)
    case 'sequence':
      return renderSequence(m.seq)
    case 'pie':
      return renderPie(m.pie)
    case 'gantt':
      return renderGantt(m.gantt)
    case 'tree':
      return renderTree(m.root, m.title)
  }
}

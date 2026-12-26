import type { Block, EditResult, Paragraph } from '../../core/docx/types'

/**
 * A block with the list markers its paragraphs have now, by their ids: those of the tables and text boxes in it too. The
 * same block when it shows them already; `made` is told of each paragraph that is another object now.
 */
export function withMarkers(b: Block, markers: Map<number, EditResult['markers'][number]>, made?: (was: Paragraph, now: Paragraph) => void): Block {
  const all = (list: Block[]): Block[] => {
    const now = list.map((x, i) => {
      const prev = list[i - 1]
      // (of the parts a page break cuts a paragraph into, the first one has the marker)
      return one(x, x.t === 'p' && prev?.t === 'p' && prev.pid === x.pid)
    })
    return now.some((x, i) => x !== list[i]) ? now : list
  }
  const one = (x: Block, part: boolean): Block => {
    if (x.t === 'tbl') {
      const rows = x.rows.map((r) => {
        const cells = r.cells.map((c) => {
          const blocks = all(c.blocks)
          return blocks === c.blocks ? c : { ...c, blocks }
        })
        return cells.some((c, i) => c !== r.cells[i]) ? { ...r, cells } : r
      })
      return rows.some((r, i) => r !== x.rows[i]) ? { ...x, rows } : x
    }
    if (x.t !== 'p') return x
    let now = x
    const m = part || x.pid === undefined ? undefined : markers.get(x.pid)
    const marker = m ? { text: m.text, s: m.s, tab: m.tab } : undefined
    if (m !== undefined && JSON.stringify([marker, m?.lst]) !== JSON.stringify([x.marker, x.lst])) now = { ...x, marker, lst: m?.lst }
    if (x.runs.some((r) => r.t === 'box')) {
      const runs = x.runs.map((r) => {
        const blocks = r.t === 'box' ? all(r.blocks) : undefined
        return r.t === 'box' && blocks !== r.blocks ? { ...r, blocks: blocks! } : r
      })
      if (runs.some((r, i) => r !== x.runs[i])) now = { ...now, runs }
    }
    if (now !== x) made?.(x, now)
    return now
  }
  return one(b, false)
}

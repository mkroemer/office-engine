import { noteKey, type Block, type EditResult, type ListMarker, type Paragraph } from '../../core/docx/types'

/** the marker a paragraph holds, of what an edit answered for it (which says the kind of list too) */
export function markerIn(m: EditResult['markers'][number] | undefined): ListMarker | undefined {
  if (!m) return undefined
  const { lst: _, ...marker } = m
  return marker
}

/**
 * A block with each of its paragraphs as `change` gives it, those of the tables and text boxes in it too (`part`: a
 * later part of a paragraph a page break cuts). The same block when nothing is another object; `made` is told of each
 * paragraph that is.
 */
function mapParas(b: Block, change: (p: Paragraph, part: boolean) => Paragraph, made?: (was: Paragraph, now: Paragraph) => void): Block {
  const all = (list: Block[]): Block[] => {
    const now = list.map((x, i) => {
      const prev = list[i - 1]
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
    let now = change(x, part)
    if (now.runs.some((r) => r.t === 'box')) {
      const runs = now.runs.map((r) => {
        const blocks = r.t === 'box' ? all(r.blocks) : undefined
        return r.t === 'box' && blocks !== r.blocks ? { ...r, blocks: blocks! } : r
      })
      if (runs.some((r, i) => r !== now.runs[i])) now = { ...now, runs }
    }
    if (now !== x) made?.(x, now)
    return now
  }
  return one(b, false)
}

/** A block with the list markers its paragraphs have now, by their ids (see `mapParas`). */
export function withMarkers(b: Block, markers: Map<number, EditResult['markers'][number]>, made?: (was: Paragraph, now: Paragraph) => void): Block {
  return mapParas(
    b,
    (x, part) => {
      // (of the parts a page break cuts a paragraph into, the first one has the marker)
      const m = part || x.pid === undefined ? undefined : markers.get(x.pid)
      const marker = markerIn(m)
      return m !== undefined && JSON.stringify([marker, m?.lst]) !== JSON.stringify([x.marker, x.lst]) ? { ...x, marker, lst: m?.lst } : x
    },
    made,
  )
}

/** A block with the numbers its references to notes have now (see `mapParas`): one with a mark of its own keeps that. */
export function withNotes(b: Block, notes: NonNullable<EditResult['notes']>, made?: (was: Paragraph, now: Paragraph) => void): Block {
  const shows = (r: Paragraph['runs'][number]) => (r.t === 'ref' && r.note && r.own === undefined ? notes[noteKey(r.note)] : undefined)
  return mapParas(
    b,
    (x) => {
      const old = (r: Paragraph['runs'][number]) => shows(r) !== undefined && (r as { text: string }).text !== shows(r)
      return x.runs.some(old) ? { ...x, runs: x.runs.map((r) => (r.t === 'ref' && old(r) ? { ...r, text: shows(r)! } : r)) } : x
    },
    made,
  )
}

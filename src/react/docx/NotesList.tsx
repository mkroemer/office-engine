/** The footnotes and endnotes after the pages of a document's web page (the pages have their references only) */
import type { CSSProperties } from 'react'
import { cssColor } from '../../core/color'
import { listPlaces } from '../../core/docx/structure'
import type { Block } from '../../core/docx/types'
import { beside } from '../../core/docx/spacing'
import { BlockView, frameOf, placeOf, spaceAround, type RenderCtx } from './render'
import { eachParagraph, type Notes } from './walk'

/** each note referred to in `blocks`, in the order of the references, with the mark its reference shows */
function citedIn(blocks: Block[], notes: Notes) {
  const out = new Map<string, { label: string; blocks: Block[] }>()
  eachParagraph(blocks, (p) => {
    for (const r of p.runs) {
      if (r.t !== 'ref' || !r.note) continue
      const [kind, id] = r.note
      const note = notes[kind].get(id)
      if (note && !out.has(`${kind}-${id}`)) out.set(`${kind}-${id}`, { label: r.own ?? r.text, blocks: note })
    }
  })
  return out
}

/** `back`: the color of the pages, which their text was chosen for */
export function notesList(blocks: Block[], notes: Notes, ctx: RenderCtx, docStyle: CSSProperties, back?: string) {
  const cited = citedIn(blocks, notes)
  if (!cited.size) return undefined
  return (
    <div className="de-print-notes de-doc" style={{ ...docStyle, background: cssColor(back) }}>
      <hr />
      {[...cited].map(([key, note]) => {
        const places = listPlaces(note.blocks)
        return (
          <div key={key} id={`note-${key}`} className="de-print-note">
            <a href={`#noteref-${key}`}>{note.label} ↩</a>
            <div>
              {note.blocks.map((b, i) => (
                <BlockView key={i} block={b} ctx={ctx} place={placeOf(places, b)} {...spaceAround(b, beside(note.blocks, i, -1), beside(note.blocks, i, 1), ctx.addSpace)} frame={frameOf(note.blocks, i)} />
              ))}
            </div>
          </div>
        )
      })}
    </div>
  )
}

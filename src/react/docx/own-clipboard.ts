/**
 * What is copied or cut in the editor is kept here as the document holds it, under a token the clipboard's HTML carries
 * (`data-oe-clip`): pasted into the same document it is the paragraphs themselves, with everything they have. Nothing of
 * the model is written to the clipboard, so nothing from outside can come in this way. Another document, tab or editor
 * has not the token and reads the HTML.
 *
 * What may be in a document only once (a note's reference, a comment's range, a chart) is brought when the document
 * has it nowhere else, and left out otherwise: a copy is that by what the document holds, not by how it was made.
 */
import type { Block, Inline } from '../../core/docx/types'
import { noteKey } from '../../core/docx/types'

export interface Clip {
  /** whole blocks, and last the text of a paragraph whose mark is not copied (empty when the copy ends with a mark) */
  blocks: Block[]
  /** the copy is one paragraph, all of its text */
  whole?: boolean
  /** cells of a table, selected as cells */
  cells?: boolean
  /** that last paragraph is none of the document's */
  closed?: boolean
  /** cut or moved: what it holds left the document */
  cut: boolean
  /** moved by a drag, which may put it in before it takes it out */
  moved?: boolean
}

const KEPT = 50

export class Clipboard {
  private clips = new Map<string, { clip: Clip; text: string }>()

  /** `html` with the token `clip` is kept under; `text`: the plain text written beside it */
  keep(clip: Clip, html: string, text: string): string {
    const token = Math.random().toString(36).slice(2, 12)
    this.clips.set(token, { clip, text: plain(text) })
    if (this.clips.size > KEPT) this.clips.delete(this.clips.keys().next().value!)
    const attr = ` data-oe-clip="${token}"`
    return /^\s*<[a-z]/i.test(html) ? html.replace(/^(\s*<[a-z\d]+)/i, `$1${attr}`) : `<span${attr}></span>${html}`
  }

  /** the clip the clipboard still holds: not where its text is another by now (edited elsewhere, the token kept) */
  find(html: string, text: string): Clip | undefined {
    const token = /\sdata-oe-clip="([a-z\d]{1,20})"/.exec(html)?.[1]
    const kept = token ? this.clips.get(token) : undefined
    return kept && kept.text === plain(text) ? kept.clip : undefined
  }
}

/** a text as it may come back: systems write line ends their own way */
const plain = (text: string) => text.replace(/\r\n?/g, '\n').replace(/\u00a0/g, ' ').replace(/\n+$/, '')

/** every run of these blocks, in table cells and text boxes too */
export function eachRun(blocks: Block[], fn: (r: Inline) => void) {
  for (const b of blocks) {
    if (b.t === 'p') {
      for (const r of b.runs) {
        fn(r)
        if (r.t === 'box') eachRun(r.blocks, fn)
      }
    } else if (b.t === 'tbl') for (const row of b.rows) for (const c of row.cells) eachRun(c.blocks, fn)
  }
}

/**
 * What names a thing a document can have only once; undefined: it can have it any number of times. `marks`: a footnote
 * may have several marks (a Markdown document)
 */
export function onceKey(r: Inline, marks = false): string | undefined {
  if (r.t === 'ref' && r.note) return marks ? undefined : noteKey(r.note)
  // (a chart, a diagram, an embedded object: parts of their own. A shape with no size and no name is a piece of a run
  // that is written back as it is, a field's instruction for one, which every copy of the field needs)
  if (r.t === 'shape' && r.src && !r.fc && !r.rule && (r.chart || r.diagram || r.label)) return `obj:${r.src.join('.')}`
  return undefined
}

/** what of the things that can be there once, and of the comment threads, `blocks` hold: by how much of them */
export function held(blocks: Block[]): Map<string, number> {
  const out = new Map<string, number>()
  const add = (key: string, n: number) => out.set(key, (out.get(key) ?? 0) + n)
  eachRun(blocks, (r) => {
    // (what is struck out as deleted is not there: a note cut while changes are tracked goes where it is pasted)
    if ((r as { tc?: { k: string } }).tc?.k === 'del') return
    const key = onceKey(r)
    if (key) add(key, 1)
    for (const id of r.cm ?? []) add(`cm:${id}`, r.t === 'text' ? r.text.length : 1)
  })
  return out
}

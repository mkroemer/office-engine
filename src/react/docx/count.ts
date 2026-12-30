import { isHidden } from '../../core/docx/table-look'
import { noteKey, type Block, type Inline } from '../../core/docx/types'
import type { Notes } from './walk'

/**
 * Word counts what stands between two spaces as a word, a dash or a number too, and CJK ideographs and kana as one word
 * each (the punctuation between those is of none).
 */
const CJK = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u
const WS = /\s/u
/** what is not seen: format and control characters, the place of an object */
const UNSEEN = /[\p{Cf}\p{Cc}\uFFFC]/u
const WORD = /[\p{L}\p{N}]/u

export function countWords(text: string): number {
  let n = 0
  /** what stands since the last space: letters after the last ideograph, an ideograph, any other sign */
  let letters = false
  let ideograph = false
  let sign = false
  const end = () => {
    if (letters || (sign && !ideograph)) n++
    letters = ideograph = sign = false
  }
  for (const ch of text) {
    if (WS.test(ch)) end()
    else if (CJK.test(ch)) {
      if (letters) n++
      n++
      letters = sign = false
      ideograph = true
    } else if (WORD.test(ch)) letters = true
    else if (!UNSEEN.test(ch)) sign = true
  }
  end()
  return n
}

/** the words of some blocks without their notes, and which notes they call (by `noteKey`) */
export interface Count {
  words: number
  notes: string[]
}

/** the text of a paragraph as it is counted: without tracked deletions, note marks and objects */
const textOf = (runs: Inline[]) =>
  runs.map((r) => (r.t === 'shape' || r.t === 'box' || r.t === 'img' || r.tc?.k === 'del' ? '' : r.t === 'field' ? '1' : r.t === 'ref' && r.note ? (r.own ?? '') : r.text)).join('')

function countRuns(runs: Inline[], known: WeakMap<Block, Count>, into: Count) {
  into.words += countWords(textOf(runs))
  for (const r of runs) {
    if ('tc' in r && r.tc?.k === 'del') continue
    if (r.t === 'box' && !r.hidden) add(tally(r.blocks, known), into)
    else if (r.t === 'ref' && r.note) into.notes.push(noteKey(r.note))
  }
}

const add = (c: Count, into: Count) => {
  into.words += c.words
  for (const x of c.notes) into.notes.push(x)
}

/**
 * The words of blocks, those of their tables and text boxes too. What each block has is kept in `known` (one that
 * changes is another object), so that counting again while someone types does not read the document again.
 */
export function tally(blocks: Block[], known: WeakMap<Block, Count>): Count {
  const all: Count = { words: 0, notes: [] }
  for (const b of blocks) {
    let c = known.get(b)
    if (!c) {
      c = { words: 0, notes: [] }
      if (b.t === 'p') countRuns(b.runs, known, c)
      else if (b.t === 'tbl') for (const r of b.rows) if (!isHidden(r)) for (const cell of r.cells) add(tally(cell.blocks, known), c)
      known.set(b, c)
    }
    add(c, all)
  }
  return all
}

const blocksOf = (key: string, notes: Notes | undefined) => {
  const [kind, id] = [key.slice(0, key.indexOf(':')), key.slice(key.indexOf(':') + 1)]
  return notes?.[kind as 'foot' | 'end'].get(id)
}

/** which notes of a count are not in `notes` */
export const uncounted = (c: Count, notes: Notes | undefined) => [...new Set(c.notes)].filter((k) => !blocksOf(k, notes))

/** the words of a count with those of its notes, each note once */
export function withNotes(c: Count, notes: Notes | undefined, known: WeakMap<Block, Count>): number {
  let n = c.words
  for (const k of new Set(c.notes)) n += tally(blocksOf(k, notes) ?? [], known).words
  return n
}

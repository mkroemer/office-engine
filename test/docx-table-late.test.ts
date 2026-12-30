/**
 * The worker converts the paragraphs of cells that came to another part of their table, though no one asked it to. Its
 * answer may come after they were written again: the page has to get their looks all the same.
 */
import { describe, expect, test } from 'bun:test'
import { opInsert } from '../src/react/edit/input'
import { bareDocx } from './docx-builder'
import { bandBody as body, bandStyle as style, caret, load, looks, tableAt } from './docx-table-harness'

/** the table with an id of the editor's: a row was added and settled */
async function opened() {
  const d = await load(await bareDocx(body, { styles: style }))
  d.ed.input.lastSel = caret('0.3.0.0')
  d.ed.tableOp('rowBelow')
  await d.settle()
  return d
}
type Doc = Awaited<ReturnType<typeof opened>>
const run = (d: Doc, pa: string, op: 'delRow' | 'rowAbove' | 'rowBelow') => {
  d.ed.input.lastSel = caret(pa)
  d.ed.tableOp(op)
}
const check = async (d: Doc) => {
  await d.settle()
  const again = await d.reopen()
  expect(looks(tableAt(d.blocks))).toEqual(looks(tableAt(again.blocks)))
  again.close()
  d.close()
}

describe('a command, and more before its answer came', () => {
  const cases: [string, (d: Doc) => void][] = [
    ['typing in the new header row', (d) => (run(d, '0.0.0.0', 'delRow'), opInsert(d.ed, caret('0.0.0.0'), 'x'))],
    ['typing in a body cell', (d) => (run(d, '0.0.0.0', 'delRow'), opInsert(d.ed, caret('0.2.1.0'), 'x'))],
    ['typing letter after letter', (d) => (run(d, '0.0.0.0', 'delRow'), [...'abc'].forEach((c) => opInsert(d.ed, caret('0.1.0.0'), c)))],
    ['a row inserted above the header, then typing', (d) => (run(d, '0.0.0.0', 'rowAbove'), opInsert(d.ed, caret('0.2.0.0'), 'x'))],
    ['two commands in a row', (d) => (run(d, '0.0.0.0', 'delRow'), run(d, '0.0.0.0', 'rowBelow'))],
    ['two commands and typing', (d) => (run(d, '0.0.0.0', 'delRow'), run(d, '0.1.0.0', 'delRow'), opInsert(d.ed, caret('0.0.0.0'), 'x'))],
    ['undo', (d) => (run(d, '0.0.0.0', 'delRow'), d.ed.undo())],
    ['undo, redo and typing', (d) => (run(d, '0.0.0.0', 'delRow'), d.ed.undo(), d.ed.redo(), opInsert(d.ed, caret('0.1.1.0'), 'x'))],
  ]
  for (const [name, act] of cases)
    test(name, async () => {
      const d = await opened()
      act(d)
      await check(d)
    })
})

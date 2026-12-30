/** Repeat, the F4 of Word and Excel (#444): the last command, done again to what is selected then */
import { expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { Repeat } from '../src/react/edit/repeat'
import { opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'
import { docxRoom } from './docx-room'
import { load, textOf } from './docx-table-harness'

const range = (a: string, o: number, f: string, e: number): Sel => ({ a: { pa: a, o }, f: { pa: f, o: e } })
const body = para('one') + para('two') + para('three') + table([['a1', 'b1'], ['a2', 'b2']])
const open = async () => {
  const d = await load(await bareDocx(body))
  const at = (sel: Sel) => void (d.ed.input.lastSel = sel)
  const p = (pa: string) => d.ed.para(pa)!
  const bold = (pa: string) => p(pa).runs.map((r) => (r.t === 'text' && r.s.b ? r.text : '')).join('')
  return { ...d, at, p, bold }
}
const rows = (blocks: Block[]) => blocks.flatMap((b) => (b.t === 'tbl' ? [b.rows.length] : []))

test('the outer command of those run inside one another is kept, and only one that made an edit', () => {
  const log: string[] = []
  const r = new Repeat<null>()
  const run = (name: string, edits: boolean, inside?: () => void) =>
    r.command(() => run(name, edits, inside), () => {
      inside?.()
      log.push(name)
      if (edits) r.edited()
    })
  r.repeat(null)
  run('outer', true, () => run('inner', true))
  run('nothing', false)
  log.length = 0
  r.repeat(null)
  expect(log).toEqual(['inner', 'outer'])
  r.edited()
  log.length = 0
  r.repeat(null)
  expect(log).toEqual([])
})

test('a format is done again with what it gave, not toggled the other way', async () => {
  const d = await open()
  d.at(range('0', 0, '0', 3))
  d.ed.toggle('b')
  d.at(range('1', 0, '1', 3))
  d.ed.again()
  expect(d.bold('1')).toBe('two')
  // (on text that has it already it stays: the command was "bold on")
  d.ed.again()
  expect(d.bold('1')).toBe('two')
  d.ed.toggle('b')
  d.at(range('0', 0, '0', 3))
  d.ed.again()
  expect(d.bold('0')).toBe('')
  d.close()
})

test('paragraph settings, lists, indents and the dialog go to the paragraphs selected then, and are saved', async () => {
  const d = await open()
  const [first, second] = [range('0', 1, '0', 1), range('1', 1, '1', 1)]
  const cases: [string, () => void, (p: Paragraph) => unknown][] = [
    ['alignment', () => d.ed.setPara({ align: 'center' }, { align: 'center' }), (p) => p.ps.align],
    ['a list', () => d.ed.toggleList('bullet'), (p) => p.pd?.list],
    ['an indent', () => d.ed.indent(1), (p) => p.pd?.ilvl],
    ['the dialog', () => d.ed.setShape(d.ed.paraShape()!.paras, { before: 24 }), (p) => p.ps.before],
    ['space after', () => d.ed.toggleSpace('after'), (p) => p.ps.after],
  ]
  for (const [name, command, look] of cases) {
    d.at(first)
    command()
    await d.settle()
    d.at(second)
    d.ed.again()
    await d.settle()
    expect([name, look(d.p('1'))]).toEqual([name, look(d.p('0'))])
    expect([name, look(d.p('1'))]).not.toEqual([name, look(d.p('2'))])
  }
  const again = await d.reopen()
  expect(again.ed.para('1')!.ps.align).toBe('center')
  again.close()
  d.close()
})

test('a row of a table and a deletion are done again; where they cannot be, nothing is', async () => {
  const d = await open()
  d.at(range('3.0.0.0', 0, '3.0.0.0', 0))
  d.ed.tableOp('rowBelow')
  d.ed.again()
  expect(rows(d.blocks)).toEqual([4])
  // (outside a table there is no row to insert, and no step of Undo)
  d.at(range('0', 0, '0', 0))
  const was = JSON.stringify(d.blocks)
  d.ed.again()
  expect(JSON.stringify(d.blocks)).toBe(was)
  d.at(range('0', 0, '0', 1))
  d.ed.deleteSelection()
  d.at(range('1', 0, '1', 2))
  d.ed.again()
  expect([textOf(d.p('0')), textOf(d.p('1'))]).toEqual(['ne', 'o'])
  // (a caret: nothing is selected to delete)
  d.at(range('2', 2, '2', 2))
  d.ed.again()
  expect(textOf(d.p('2'))).toBe('three')
  d.close()
})

test('what was undone comes back first; typing leaves nothing to repeat', async () => {
  const d = await open()
  d.at(range('0', 0, '0', 3))
  d.ed.toggle('b')
  d.ed.undo()
  d.at(range('1', 0, '1', 3))
  d.ed.again()
  expect([d.bold('0'), d.bold('1')]).toEqual(['one', ''])
  d.ed.again()
  expect(d.bold('1')).toBe('two')
  opInsert(d.ed, range('2', 0, '2', 0), 'x')
  d.at(range('2', 0, '2', 6))
  d.ed.again()
  expect(d.bold('2')).toBe('')
  d.close()
})

test('in a room it is a command like any other, and Undo takes it back alone', async () => {
  const shape = (blocks: Block[]) => blocks.map((b) => (b.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? [r.text, !!r.s.b] : [])) : b.t))
  const { a, shows } = await docxRoom(body, shape)
  a.ed.input.lastSel = range('0', 0, '0', 3)
  a.ed.toggle('b')
  await shows()
  a.ed.input.lastSel = range('1', 0, '1', 3)
  a.ed.again()
  expect(((await shows()) as unknown[]).slice(0, 2)).toEqual([[['one', true]], [['two', true]]])
  a.ed.undo()
  expect(((await shows()) as unknown[]).slice(0, 2)).toEqual([[['one', true]], [['two', false]]])
})

test('a command that was refused is not the one kept, and one can be forgotten', () => {
  const r = new Repeat<string[]>()
  const done: string[] = []
  const run = (name: string) => r.command((on) => on.push(name), () => r.edited())
  run('a')
  run('b')()
  r.repeat(done)
  expect(done).toEqual(['a'])
  const [c, d] = [run('c'), run('d')]
  c()
  d()
  r.repeat(done)
  expect(done).toEqual(['a', 'a'])
  r.forget()
  r.repeat(done)
  expect(done).toEqual(['a', 'a'])
})

test('a mark chosen at the caret leaves nothing older to repeat; done again at a caret, the command stays', async () => {
  const d = await open()
  d.at(range('0', 0, '0', 3))
  d.ed.toggle('i')
  d.at(range('1', 1, '1', 1))
  d.ed.toggle('b')
  d.at(range('2', 0, '2', 5))
  d.ed.again()
  expect(d.p('2').runs.some((r) => r.t === 'text' && r.s.i)).toBe(false)

  d.at(range('0', 0, '0', 3))
  d.ed.toggle('b')
  d.at(range('1', 1, '1', 1))
  d.ed.again()
  d.at(range('2', 0, '2', 5))
  d.ed.again()
  expect(d.bold('2')).toBe('three')
  d.close()
})

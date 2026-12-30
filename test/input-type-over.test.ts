/** Text typed or pasted over a paragraph chosen with a triple click, whose selection ends at the start of the next one (#661) */
import { describe, expect, test } from 'bun:test'
import { opBackspace, opDeleteForward, opInsert, opInsertRuns, type RichHost, type RichPara } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'

type Para = RichPara & { kind?: string }
/** a host of paragraphs of plain text (`kind`: what else a paragraph is); `all`: all of the text is selected */
function host(lines: (string | Para)[], all = false) {
  let paras: Para[] = lines.map((x) => (typeof x === 'string' ? { runs: x ? [{ t: 'text', text: x } as RRun] : [] } : x))
  let at: Sel | undefined
  let steps = 0
  const h: RichHost<Para> = {
    para: (pa) => paras[Number(pa)],
    span: (a, b) => paras.slice(Number(a), Number(b) + 1).map((_, i) => String(Number(a) + i)),
    prev: (pa) => (Number(pa) ? String(Number(pa) - 1) : undefined),
    next: (pa) => (Number(pa) < paras.length - 1 ? String(Number(pa) + 1) : undefined),
    cmp: (a, b) => Number(a) - Number(b),
    withRuns: (p, runs) => ({ ...p, runs }),
    split: (p, l, r) => [{ ...p, runs: l }, { ...p, runs: r }],
    join: (a, _b, runs) => ({ ...a, runs }),
    keepsLines: (p) => p.kind === 'code',
    allSelected: () => all,
    replace(pas, next, sel) {
      paras = [...paras.slice(0, Number(pas[0])), ...next, ...paras.slice(Number(pas[0]) + pas.length)]
      at = sel
      steps++
    },
    undo() {},
    redo() {},
  }
  return { h: h as RichHost, texts: () => paras.map((p) => (p.kind ? `${p.kind}:` : '') + runsText(p.runs)), at: () => `${at!.f.pa}:${at!.f.o}`, steps: () => steps }
}
const sel = (a: string, ao: number, f: string, fo: number): Sel => ({ a: { pa: a, o: ao }, f: { pa: f, o: fo } })
const run = (text: string) => ({ t: 'text', text, s: {} }) as RRun
const FOUR = ['First', 'Second', 'Third', 'Fourth']
const SECOND = sel('1', 0, '2', 0)

describe('over a whole paragraph', () => {
  test('typed text takes its place, the next paragraph stays', () => {
    const t = host(FOUR)
    opInsert(t.h, SECOND, 'New')
    expect(t.texts()).toEqual(['First', 'New', 'Third', 'Fourth'])
    expect([t.at(), t.steps()]).toEqual(['1:3', 1])
  })
  test('selected upwards, over several paragraphs, over an empty one', () => {
    for (const [s, want] of [
      [sel('2', 0, '1', 0), ['First', 'New', 'Third', 'Fourth']],
      [sel('0', 0, '2', 0), ['New', 'Third', 'Fourth']],
      [sel('0', 0, '3', 0), ['New', 'Fourth']],
    ] as const) {
      const t = host(FOUR)
      opInsert(t.h, s, 'New')
      expect(t.texts()).toEqual([...want])
    }
    const t = host(['First', '', 'Third'])
    opInsert(t.h, SECOND, 'New')
    expect(t.texts()).toEqual(['First', 'New', 'Third'])
  })
  test('what each paragraph is stays its own', () => {
    const t = host([{ runs: [run('Title')], kind: 'heading' }, 'Body'])
    opInsert(t.h, sel('0', 0, '1', 0), 'New title')
    expect(t.texts()).toEqual(['heading:New title', 'Body'])
  })
  test('pasted: one line, several, runs, a line break in it', () => {
    const t = host(FOUR)
    opInsert(t.h, SECOND, 'one\ntwo')
    expect(t.texts()).toEqual(['First', 'one', 'two', 'Third', 'Fourth'])
    expect(t.at()).toBe('2:3')
    opInsertRuns(t.h, sel('1', 0, '3', 0), [[run('a '), run('b')]])
    expect(t.texts()).toEqual(['First', 'a b', 'Third', 'Fourth'])
    opInsert(t.h, SECOND, '\n', { label: 'linebreak' })
    expect(t.texts()).toEqual(['First', '\n', 'Third', 'Fourth'])
  })
  test('pasted text that ends with a line break: no empty paragraph, the caret goes to the next one', () => {
    const t = host(['First', { runs: [run('Title')], kind: 'heading' }, 'Third'])
    opInsert(t.h, SECOND, 'Pasted\n')
    expect(t.texts()).toEqual(['First', 'heading:Pasted', 'Third'])
    expect([t.at(), t.steps()]).toEqual(['2:0', 1])
    opInsert(t.h, sel('0', 0, '1', 0), 'one\ntwo\n\n')
    expect(t.texts()).toEqual(['one', 'two', '', 'heading:Pasted', 'Third'])
    expect(t.at()).toBe('3:0')
    // (over a part of a paragraph, or with the caret, it is a paragraph)
    opInsert(t.h, sel('4', 0, '4', 5), 'x\n')
    expect(t.texts().slice(4)).toEqual(['x', ''])
  })
  test('code: its lines stay in the block', () => {
    const t = host([{ runs: [run('a = 1\nb = 2')], kind: 'code' }, 'Text'])
    opInsert(t.h, sel('0', 0, '1', 0), 'x\ny\n')
    expect(t.texts()).toEqual(['code:x\ny\n', 'Text'])
  })
})

describe('as before', () => {
  test('Delete and Backspace take the end of the paragraph along', () => {
    for (const op of [opBackspace, opDeleteForward]) {
      const t = host(FOUR)
      op(t.h, SECOND)
      expect(t.texts()).toEqual(['First', 'Third', 'Fourth'])
      expect(t.at()).toBe('1:0')
    }
    const t = host(FOUR)
    opInsert(t.h, SECOND, '')
    expect(t.texts()).toEqual(['First', 'Third', 'Fourth'])
  })
  test('a selection from inside a paragraph, or into the next one, joins the two', () => {
    const t = host(FOUR)
    opInsert(t.h, sel('0', 3, '1', 0), 'x')
    expect(t.texts()).toEqual(['FirxSecond', 'Third', 'Fourth'])
    opInsert(t.h, sel('0', 0, '1', 2), 'y')
    expect(t.texts()).toEqual(['yird', 'Fourth'])
  })
  test('all of the text with an empty last paragraph: that one goes too', () => {
    const t = host(['One', 'Two', ''], true)
    opInsert(t.h, sel('0', 0, '2', 0), 'New')
    expect(t.texts()).toEqual(['New'])
    // (the same two ends, by a triple click on the line before it)
    const u = host(['Two', ''])
    opInsert(u.h, sel('0', 0, '1', 0), 'New')
    expect(u.texts()).toEqual(['New', ''])
  })
})

/** Tab and Shift+Tab over selected paragraphs: the indent, not a tab character in their place (#636) */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, item, listParts, para, table } from './docx-builder'
import { closeAll, type Doc, open, textOf } from './odt-check'

afterEach(closeAll)

const FIVE = ['Start', 'First', 'Second', 'Third', 'End'].map((t) => para(t)).join('')
const LIST = listParts('<w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>', '<w:numFmt w:val="bullet"/><w:lvlText w:val="◦"/>')
const docx = async (body: string, parts = {}) => open(await bareDocx(body, parts), {}, 'x.docx')
const sel = (a: string, ao: number, f = a, fo = ao): Sel => ({ a: { pa: a, o: ao }, f: { pa: f, o: fo } })
/** Tab as the key does it: handled or not */
const tab = async (d: Doc, s: Sel, shift = false) => {
  d.ed.input.lastSel = s
  const handled = d.ed.tab(s, shift)
  await d.settle()
  return handled
}
/** each paragraph with its indent (points), or its level when it is in a list */
const said = (bs: Block[]): string[] => bs.flatMap((b) => (b.t === 'p' ? [`${textOf(b as Paragraph)} ${b.lst ? `L${b.ilvl ?? 0}` : (b.ps.indL ?? 0)}`] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => said(c.blocks))) : []))
const shown = (d: Doc) => said(d.st.blocks)
const saved = async (d: Doc) => shown(await open((await d.client.call('save')) as Blob, {}, 'again.docx'))

describe('Tab with paragraphs selected', () => {
  test('several: each gets the indent, Shift+Tab takes it back; one step each', async () => {
    const d = await docx(FIVE)
    const three = sel('1', 0, '3', 5)
    expect(await tab(d, three)).toBe(true)
    const once = ['Start 0', 'First 36', 'Second 36', 'Third 36', 'End 0']
    expect(shown(d)).toEqual(once)
    expect(await saved(d)).toEqual(once)
    await tab(d, three)
    expect(shown(d)[2]).toBe('Second 72')
    await tab(d, three, true)
    expect(shown(d)).toEqual(once)
    for (let i = 0; i < 3; i++) d.ed.undo()
    await d.settle()
    expect([shown(d), d.ed.canUndo]).toEqual([['Start 0', 'First 0', 'Second 0', 'Third 0', 'End 0'], false])
  })
  test('from inside one into the next, selected upwards, and the end of a paragraph alone', async () => {
    for (const s of [sel('1', 2, '2', 3), sel('2', 3, '1', 2)]) {
      const d = await docx(FIVE)
      expect(await tab(d, s)).toBe(true)
      expect(shown(d)).toEqual(['Start 0', 'First 36', 'Second 36', 'Third 0', 'End 0'])
    }
    // (a triple click ends at the start of the next one: nothing of that is selected)
    for (const o of [0, 5]) {
      const d = await docx(FIVE)
      expect(await tab(d, sel('1', o, '2', 0))).toBe(true)
      expect(shown(d)).toEqual(['Start 0', 'First 36', 'Second 0', 'Third 0', 'End 0'])
    }
  })
  test('one whole paragraph; not the caret, nor a part of the line', async () => {
    const d = await docx(FIVE + para(''))
    expect(await tab(d, sel('1', 0, '1', 5))).toBe(true)
    expect(shown(d)[1]).toBe('First 36')
    for (const s of [sel('2', 0), sel('2', 6), sel('2', 0, '2', 5), sel('2', 1, '2', 6), sel('5', 0)]) for (const shift of [false, true]) expect(await tab(d, s, shift)).toBe(false)
    expect(shown(d)).toEqual(['Start 0', 'First 36', 'Second 0', 'Third 0', 'End 0', ' 0'])
  })
  test('list items and other paragraphs together, whichever the selection starts in', async () => {
    for (const s of [sel('0', 0, '2', 4), sel('2', 4, '0', 0)]) {
      const d = await docx(para('Text') + item('Item') + para('More'), LIST)
      expect(await tab(d, s)).toBe(true)
      expect(shown(d)).toEqual(['Text 36', 'Item L1', 'More 36'])
      await tab(d, s, true)
      expect(await saved(d)).toEqual(['Text 0', 'Item L0', 'More 0'])
    }
  })
  test('Shift+Tab with nothing to take back is no step, and Redo stays', async () => {
    const d = await docx(FIVE + item('Item'), LIST)
    await tab(d, sel('1', 0, '2', 6))
    d.ed.undo()
    await d.settle()
    expect(await tab(d, sel('1', 0, '5', 4), true)).toBe(true)
    expect([d.ed.canUndo, d.ed.canRedo]).toEqual([false, true])
    // an indent to the left of the margin is not made an indent of nothing
    const e = await docx(para('Out', '<w:ind w:left="-200"/>') + para('In', '<w:ind w:left="200"/>'))
    await tab(e, sel('0', 0, '1', 2), true)
    expect(shown(e)).toEqual(['Out -10', 'In 0'])
  })
  test('over a table: what is in it too, nothing goes; in a table Tab still goes to the next cell', async () => {
    const d = await docx(para('Above') + table([['a', 'b']]) + para('Below'))
    const before = shown(d)
    // (several cells selected too: to the one after, or before, the cell the selection ends in)
    for (const s of [sel('1.0.0.0', 0, '1.0.0.0', 1), sel('1.0.1.0', 1, '1.0.0.0', 0)]) for (const shift of [false, true]) expect(await tab(d, s, shift)).toBe(true)
    expect(await tab(d, sel('1.0.0.0', 0, '1.0.1.0', 1), true)).toBe(true)
    expect([shown(d), d.ed.canUndo]).toEqual([before, false])
    expect(await tab(d, sel('0', 0, '2', 5))).toBe(true)
    expect(shown(d)).toEqual(['Above 36', 'a 36', 'b 36', 'Below 36'])
    d.ed.undo()
    await d.settle()
    expect([shown(d), d.ed.canUndo]).toEqual([before, false])
  })
  test('from a cell to text outside its table, or into another table: what the indent buttons indent, whichever way it was selected (#215)', async () => {
    const body = para('Above') + table([['a', 'b'], ['c', 'd']]) + para('Below') + table([['e', 'f']]) + para('End')
    for (const [a, ao, f, fo, want] of [
      ['1.0.1.0', 0, '2', 5, ['Above 0', 'a 0', 'b 36', 'c 36', 'd 36', 'Below 36', 'e 0', 'f 0', 'End 0']],
      ['0', 0, '1.0.1.0', 1, ['Above 36', 'a 36', 'b 36', 'c 0', 'd 0', 'Below 0', 'e 0', 'f 0', 'End 0']],
      ['1.1.1.0', 0, '3.0.0.0', 1, ['Above 0', 'a 0', 'b 0', 'c 0', 'd 36', 'Below 36', 'e 36', 'f 0', 'End 0']],
    ] as const)
      for (const s of [sel(a, ao, f, fo), sel(f, fo, a, ao)]) {
        const [d, by] = [await docx(body), await docx(body)]
        const before = shown(d)
        by.ed.input.lastSel = s
        by.ed.indent(1)
        await by.settle()
        expect(await tab(d, s)).toBe(true)
        expect(shown(d)).toEqual([...want])
        expect(shown(d)).toEqual(shown(by))
        expect(await saved(d)).toEqual([...want])
        await tab(d, s, true)
        expect(shown(d)).toEqual(before)
        d.ed.undo(), d.ed.undo()
        await d.settle()
        expect([shown(d), d.ed.canUndo]).toEqual([before, false])
      }
  })
  test('tracked changes: no text is struck out', async () => {
    const d = await docx(FIVE)
    d.ed.setTracking(true)
    await tab(d, sel('1', 0, '3', 5))
    expect(d.ed.changeCount()).toBe(0)
    expect(shown(d)[3]).toBe('Third 36')
  })
})

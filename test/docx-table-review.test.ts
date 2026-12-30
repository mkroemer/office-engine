/** Suggesting around tables: what Enter above a table inserts, and accept / reject over selections that hold tables. */
import { describe, expect, test } from 'bun:test'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import type { Block, Table } from '../src/core/docx/types'
import { bareDocx, para } from './docx-builder'
import { caret, load, textOf } from './docx-table-harness'

const tbl = (...texts: string[]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${texts.map(() => '<w:gridCol w:w="3000"/>').join('')}</w:tblGrid><w:tr>${texts.map((t) => `<w:tc><w:tcPr/>${para(t)}</w:tc>`).join('')}</w:tr></w:tbl>`
const shape = (blocks: Block[]) =>
  blocks.filter((b) => b.t !== 'sect').map((b) => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.map((c) => c.blocks.map(textOf).join('/'))) : textOf(b)))
const open = async (body: string) => {
  const d = await load(await bareDocx(body))
  d.ed.setTracking(true)
  return d
}
type Doc = Awaited<ReturnType<typeof open>>
const selectAll = (d: Doc) => {
  const sel = d.ed.all()!
  Object.assign(d.ed.input, { lastSel: sel, whole: sel })
  return sel
}
const saved = async (d: Doc) => {
  const again = await d.reopen()
  const got = shape(d.st.blocks)
  expect(shape(again.blocks)).toEqual(got)
  again.close()
  return got
}
const unmarked = async (d: Doc) => expect(await d.xml()).not.toMatch(/<w:(ins|del) /)

describe('Enter above a table while suggesting (#771)', () => {
  const above = async (text: string, presses = 1) => {
    const d = await open(tbl('x') + para('z'))
    opEnter(d.ed, caret('0.0.0.0'))
    for (let i = 1; i < presses; i++) opEnter(d.ed, caret('0'))
    if (text) opInsert(d.ed, caret('0'), text)
    await d.settle()
    expect(await d.xml()).toContain('<w:ins ')
    return d
  }
  for (const [name, text, presses] of [['an empty one', '', 1], ['two', '', 2], ['one with text', 'top', 1]] as const) {
    test(`reject all takes ${name} away; undo brings it back`, async () => {
      const d = await above(text, presses)
      const before = await saved(d)
      expect(d.ed.review(false, true)).toBeGreaterThan(0)
      expect(await saved(d)).toEqual([['x'], 'z'])
      await unmarked(d)
      d.ed.undo()
      await d.settle()
      expect(await saved(d)).toEqual(before)
      d.close()
    })
    test(`accept all keeps ${name}`, async () => {
      const d = await above(text, presses)
      const before = await saved(d)
      expect(d.ed.review(true, true)).toBeGreaterThan(0)
      expect(await saved(d)).toEqual(before)
      await unmarked(d)
      d.close()
    })
  }
  test('reject with the caret in it', async () => {
    const d = await above('')
    d.ed.input.lastSel = caret('0')
    expect(d.ed.review(false)).toBe(1)
    expect(await saved(d)).toEqual([['x'], 'z'])
    d.close()
  })
})

const letter = tbl('Left', 'Right') + para('one') + tbl('mid') + para('two') + tbl('Sign')
const all = [['Left', 'Right'], 'one', ['mid'], 'two', ['Sign']]

describe('accept and reject over a selection that holds tables', () => {
  for (const accept of [false, true])
    test(`Select all, ${accept ? 'accept' : 'reject'} after a suggested Delete of all`, async () => {
      const d = await open(letter)
      opDelete(d.ed, selectAll(d))
      await d.settle()
      expect(d.ed.changeCount()).toBeGreaterThan(0)
      selectAll(d)
      expect(d.ed.review(accept)).toBeGreaterThan(0)
      expect(await saved(d)).toEqual(accept ? [''] : all)
      expect(d.ed.changeCount()).toBe(0)
      await unmarked(d)
      d.ed.undo()
      await d.settle()
      expect(d.ed.changeCount()).toBeGreaterThan(0)
      d.close()
    })

  test('from a paragraph across a table into another: those between, and no more', async () => {
    const d = await open(letter)
    opDelete(d.ed, selectAll(d))
    await d.settle()
    d.ed.input.lastSel = { a: { pa: '1', o: 0 }, f: { pa: '3', o: 3 } }
    // (the three texts, the mark of the first paragraph and the row)
    expect(d.ed.review(false)).toBe(5)
    await d.settle()
    const xml = await d.xml()
    for (const word of ['one', 'mid', 'two']) expect(xml).not.toContain(`>${word}</w:delText>`)
    for (const word of ['Left', 'Right', 'Sign']) expect(xml).toContain(`>${word}</w:delText>`)
    d.close()
  })

  test('over cells of one table', async () => {
    const d = await open(letter)
    opDelete(d.ed, selectAll(d))
    await d.settle()
    d.ed.input.lastSel = { a: { pa: '0.0.0.0', o: 0 }, f: { pa: '0.0.1.0', o: 5 } }
    // (all of a row: the row too)
    expect(d.ed.review(false)).toBe(3)
    await d.settle()
    expect((await d.xml()).match(/<w:delText/g)).toHaveLength(4)
    d.close()
  })
})

test('below a table inside the first cell, Enter and Backspace stay in the cell (#771)', async () => {
  const inner = tbl('in')
  const nested = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${inner}${para('x')}</w:tc></w:tr></w:tbl>`
  const paras = (d: Doc) => (d.st.blocks[0] as Table).rows[0].cells[0].blocks.map((b) => (b.t === 'tbl' ? 'table' : textOf(b)))
  const d = await load(await bareDocx(nested + para('z')))
  opEnter(d.ed, caret('0.0.0.1'))
  await d.settle()
  expect(d.st.blocks[0].t).toBe('tbl')
  expect(paras(d as Doc)).toEqual(['table', '', 'x'])
  d.close()
  const e = await load(await bareDocx(para('') + nested + para('z')))
  opBackspace(e.ed, caret('1.0.0.1'))
  await e.settle()
  expect(e.st.blocks.map((b: Block) => b.t).slice(0, 3)).toEqual(['p', 'tbl', 'p'])
  e.close()
})

describe('an inserted empty paragraph before a table, rejected (#771)', () => {
  const inserted = (inside = '') => `<w:p><w:pPr><w:rPr><w:ins w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>${inside}</w:p>`

  test('stays where it holds a bookmark, which would go with it', async () => {
    const d = await load(await bareDocx(inserted('<w:bookmarkStart w:id="0" w:name="Here"/><w:bookmarkEnd w:id="0"/>') + tbl('x') + para('z')))
    expect(d.ed.review(false, true)).toBe(1)
    expect(await saved(d)).toEqual(['', ['x'], 'z'])
    expect(await d.xml()).toContain('w:name="Here"')
    await unmarked(d)
    d.close()
  })

  test('stays where no cell of the table takes the caret', async () => {
    // (a paragraph in the middle of a field that goes over several is read only)
    const f = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
    const t = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p>${f('begin')}<w:r><w:instrText>TOC</w:instrText></w:r>${f('separate')}<w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r>${f('end')}</w:p></w:tc></w:tr></w:tbl>`
    const d = await load(await bareDocx(inserted() + t + para('z')))
    expect(d.ed.all()!.a.pa).toBe('0')
    expect(d.ed.review(false, true)).toBe(1)
    expect((await saved(d)).length).toBe(3)
    await unmarked(d)
    d.close()
  })
})

test('a comment started on a selection over a long table does not look each paragraph up among all', async () => {
  const time = async (rows: number) => {
    const d = await load(await bareDocx(para('a') + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${`<w:tr><w:tc><w:tcPr/>${para('x')}</w:tc></w:tr>`.repeat(rows)}</w:tbl>` + para('z')))
    let best = Infinity
    for (let i = 0; i < 8; i++) {
      const from = performance.now()
      const range = d.ed.commentRange(selectAll(d as Doc))!
      expect(range.pids).toHaveLength(rows + 2)
      // (nor are they once the document changed)
      d.ed.asked.keep([range])
      d.ed.asked.settled()
      best = Math.min(best, performance.now() - from)
    }
    d.close()
    return best
  }
  await time(200)
  // (8 times the rows: 64 times the time were each looked for among all)
  expect(await time(4000)).toBeLessThan(24 * Math.max(await time(500), 0.5))
}, 60_000)

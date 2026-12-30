import { describe, expect, test } from 'bun:test'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import type { Block } from '../src/core/docx/types'
import { together } from '../src/react/docx/DocxEditor'
import { bareDocx, para } from './docx-builder'
import { caret, load, textOf } from './docx-table-harness'

const cell = (text: string) => `<w:tc><w:tcPr/>${para(text)}</w:tc>`
const tbl = (...texts: string[]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${texts.map(() => '<w:gridCol w:w="3000"/>').join('')}</w:tblGrid><w:tr>${texts.map(cell).join('')}</w:tr></w:tbl>`
const empty = '<w:p/>'

/** the blocks in short: the text of a paragraph, the texts of a table's cells */
const shape = (blocks: Block[]) =>
  blocks.filter((b) => b.t !== 'sect').map((b) => (b.t === 'tbl' ? b.rows.map((r) => r.cells.map((c) => c.blocks.map(textOf).join('/'))).flat() : textOf(b)))

const open = async (body: string) => load(await bareDocx(body))
/** what the page shows, after checking that the saved file opens to the same */
const shown = async (d: Awaited<ReturnType<typeof load>>) => {
  const again = await d.reopen()
  const got = shape(d.st.blocks)
  expect(shape(again.blocks)).toEqual(got)
  again.close()
  return got
}
/** Ctrl/Cmd+A, as the page holds it: the selection, and that it is the whole document */
const selectAll = (d: Awaited<ReturnType<typeof load>>) => {
  const sel = d.ed.all()!
  Object.assign(d.ed.input, { lastSel: sel, whole: sel })
  return sel
}
const data = () => {
  const got: Record<string, string> = {}
  return { got, setData: (t: string, v: string) => void (got[t] = v) }
}

describe('a table inserted in an empty paragraph takes its place (#771)', () => {
  test('in an empty document: the table, then the paragraph; undo and redo', async () => {
    const d = await open(empty)
    d.ed.input.lastSel = caret('0')
    d.ed.insertTable(1, 1)
    await d.settle()
    opInsert(d.ed, caret('0.0.0.0'), 'cell')
    expect(await shown(d)).toEqual([['cell'], ''])
    d.ed.undo()
    d.ed.undo()
    await d.settle()
    expect(await shown(d)).toEqual([''])
    d.ed.redo()
    d.ed.redo()
    await d.settle()
    expect(await shown(d)).toEqual([['cell'], ''])
    d.close()
  })

  test('between paragraphs, and at the end', async () => {
    const d = await open(para('a') + empty + para('b'))
    d.ed.input.lastSel = caret('1')
    d.ed.insertTable(1, 1)
    expect(await shown(d)).toEqual(['a', [''], '', 'b'])
    d.close()
    const e = await open(para('a') + empty)
    e.ed.input.lastSel = caret('1')
    e.ed.insertTable(1, 1)
    expect(await shown(e)).toEqual(['a', [''], ''])
    e.close()
  })

  test('not after another table: the two would be one', async () => {
    const d = await open(tbl('a') + empty)
    d.ed.input.lastSel = caret('1')
    d.ed.insertTable(1, 1)
    expect(await shown(d)).toEqual([['a'], '', [''], ''])
    d.close()
  })
})

describe('the empty paragraph before a table can be removed (#771)', () => {
  test('Delete in it', async () => {
    const d = await open(empty + tbl('x') + para('z'))
    opDeleteForward(d.ed, caret('0'))
    expect(await shown(d)).toEqual([['x'], 'z'])
    d.ed.undo()
    await d.settle()
    expect(await shown(d)).toEqual(['', ['x'], 'z'])
    d.close()
  })

  test('Backspace at the start of the first cell, and only of the first', async () => {
    const d = await open(para('a') + empty + tbl('x', 'y') + para('z'))
    opBackspace(d.ed, caret('2.0.1.0'))
    expect(await shown(d)).toEqual(['a', '', ['x', 'y'], 'z'])
    opBackspace(d.ed, caret('2.0.0.0'))
    expect(await shown(d)).toEqual(['a', ['x', 'y'], 'z'])
    d.close()
  })

  test('it stays where it keeps two tables apart, and where it has text', async () => {
    const d = await open(tbl('a') + empty + tbl('b') + para('c') + tbl('d') + para('z'))
    opDeleteForward(d.ed, caret('1'))
    opBackspace(d.ed, caret('2.0.0.0'))
    opBackspace(d.ed, caret('4.0.0.0'))
    expect(await shown(d)).toEqual([['a'], '', ['b'], 'c', ['d'], 'z'])
    d.close()
  })

  test('Enter at the start of a table that begins the document opens a paragraph above it', async () => {
    const d = await open(tbl('x') + para('z'))
    opEnter(d.ed, caret('0.0.0.0'))
    expect(await shown(d)).toEqual(['', ['x'], 'z'])
    opInsert(d.ed, caret('0'), 'top')
    expect(await shown(d)).toEqual(['top', ['x'], 'z'])
    d.close()
  })
})

describe('an empty paragraph that carries something is not one to remove or take the place of (#771)', () => {
  const carried = [
    ['a page break before it', '<w:p><w:pPr><w:pageBreakBefore/></w:pPr></w:p>'],
    ['a bookmark', '<w:p><w:bookmarkStart w:id="1" w:name="here"/><w:bookmarkEnd w:id="1"/></w:p>'],
    ['the end of a bookmark', '<w:p><w:bookmarkEnd w:id="1"/></w:p>'],
    ['a comment’s range', '<w:p><w:commentRangeStart w:id="0"/></w:p>'],
  ] as const
  for (const [name, p] of carried) {
    test(`with ${name}: a table goes after it, and Delete before a table leaves it`, async () => {
      const d = await open(para('a') + p + para('b'))
      d.ed.input.lastSel = caret('1')
      d.ed.insertTable(1, 1)
      expect(await shown(d)).toEqual(['a', '', [''], 'b'])
      d.close()
      const e = await open(para('a') + p + tbl('x') + para('z'))
      opDeleteForward(e.ed, caret('1'))
      opBackspace(e.ed, caret('2.0.0.0'))
      expect(await shown(e)).toEqual(['a', '', ['x'], 'z'])
      e.close()
    })
  }

  test('Word’s own bookmark of the last caret place is nothing to keep', async () => {
    const d = await open('<w:p><w:bookmarkStart w:id="1" w:name="_GoBack"/><w:bookmarkEnd w:id="1"/></w:p>' + tbl('x') + para('z'))
    opDeleteForward(d.ed, caret('0'))
    expect(await shown(d)).toEqual([['x'], 'z'])
    d.close()
  })
})

test('the answers to the writes of one command keep every note’s label', () => {
  const answer = (notes?: Record<string, string>) => ({ blocks: {}, markers: {}, ...(notes ? { notes } : {}) })
  expect(together([answer({ f1: '1' }), answer({ f2: '2' }), answer()]).notes).toEqual({ f1: '1', f2: '2' })
  expect(together([answer()])).not.toHaveProperty('notes')
})

const letter = tbl('Left', 'Right') + para('Middle one') + para('Middle two') + tbl('Sign', 'Name') + empty
const form = para('One') + tbl('a') + para('Two') + tbl('b')

describe('Select all takes the tables that begin and end the document (#748)', () => {
  for (const [name, body] of [['a letter', letter], ['a form', form], ['two tables alone', tbl('a') + para('') + tbl('b')], ['one table', tbl('a', 'b')]] as const) {
    test(`Delete and typing in ${name}; undo and redo`, async () => {
      const d = await open(body)
      const before = await shown(d)
      opInsert(d.ed, selectAll(d), 'New')
      expect(await shown(d)).toEqual(['New'])
      // (the typing, then the deletion: as over any selection across a table)
      const back = async (step: 'undo' | 'redo') => {
        d.ed[step]()
        d.ed[step]()
        await d.settle()
        return shown(d)
      }
      expect(await back('undo')).toEqual(before)
      expect(await back('redo')).toEqual(['New'])
      expect(await back('undo')).toEqual(before)
      opDelete(d.ed, selectAll(d))
      expect(await shown(d)).toEqual([''])
      d.close()
    })
  }

  test('a format reaches every paragraph, as one step', async () => {
    for (const body of [letter, form]) {
      const d = await open(body)
      const bold = () => d.st.blocks.flatMap((b: Block) => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks)) : [b])).flatMap((b: Block) => (b.t === 'p' ? b.runs.flatMap((r) => (r.t === 'text' && r.text ? [!!r.s.b] : [])) : []))
      selectAll(d)
      d.ed.format({ b: true }, { b: true })
      await d.settle()
      expect(bold().length).toBeGreaterThan(1)
      expect(bold().every(Boolean)).toBe(true)
      expect((await d.xml()).match(/<w:b\/>/g)!.length).toBeGreaterThanOrEqual(bold().length)
      d.ed.setPara({ align: 'center' })
      await d.settle()
      expect((await d.xml()).match(/<w:jc w:val="center"\/>/g)!.length).toBeGreaterThanOrEqual(bold().length)
      d.ed.undo()
      d.ed.undo()
      await d.settle()
      expect(bold().some(Boolean)).toBe(false)
      expect(await d.xml()).not.toContain('<w:jc ')
      d.ed.redo()
      await d.settle()
      expect(bold().every(Boolean)).toBe(true)
      d.close()
    }
  })

  test('copy takes the tables; cut takes them away', async () => {
    const d = await open(letter)
    const c = data()
    expect(d.ed.copy(selectAll(d), c as unknown as DataTransfer, false)).toBe(true)
    for (const word of ['Left', 'Right', 'Middle one', 'Sign', 'Name']) {
      expect(c.got['text/plain']).toContain(word)
      expect(c.got['text/html']).toContain(word)
    }
    expect(c.got['text/html'].match(/<table/g)!.length).toBe(2)
    expect(d.ed.copy(selectAll(d), data() as unknown as DataTransfer, true)).toBe(true)
    expect(await shown(d)).toEqual([''])
    d.close()
  })

  test('a selection made by hand from one paragraph to another takes no more than it did', async () => {
    const d = await open(letter)
    opDelete(d.ed, { a: { pa: '1', o: 0 }, f: { pa: '2', o: 10 } })
    expect(await shown(d)).toEqual([['Left', 'Right'], '', ['Sign', 'Name'], ''])
    d.close()
  })

  test('while suggesting, all of it is marked deleted and none is lost', async () => {
    const d = await open(letter)
    const before = await shown(d)
    d.ed.setTracking(true)
    opDelete(d.ed, selectAll(d))
    await d.settle()
    expect(await shown(d)).toEqual(before)
    const xml = await d.xml()
    for (const word of ['Left', 'Right', 'Middle one', 'Middle two', 'Sign', 'Name']) expect(xml).toMatch(new RegExp(`<w:delText[^>]*>${word}</w:delText>`))
    expect(xml).not.toContain('<w:t>')
    d.ed.undo()
    await d.settle()
    expect(await d.xml()).not.toContain('<w:del ')
    d.close()
  })

  for (const [name, body, style] of [
    ['a letter', letter, '@h1'],
    ['a table between paragraphs', para('one') + tbl('mid') + para('two'), '@h1'],
  ] as const) {
    test(`“update style to match” after Select all in ${name} gives the style to all of it; one step`, async () => {
      const d = await open(body)
      const styles = () => d.st.blocks.flatMap((b: Block) => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks)) : [b])).flatMap((b: Block) => (b.t === 'p' ? [b.sid] : []))
      const before = styles()
      d.ed.input.lastSel = caret(d.ed.textStart()!.pa)
      const sel = selectAll(d)
      d.ed.format({ i: true }, { i: true })
      await d.settle()
      Object.assign(d.ed.input, { lastSel: sel, whole: sel })
      expect(await d.ed.updateStyle(style)).toBe(true)
      await d.settle()
      expect(styles()).toEqual(before.map(() => 'Heading1'))
      expect((await d.xml()).match(new RegExp(`<w:pStyle w:val="Heading1"/>`, 'g'))!.length).toBe(before.length)
      d.ed.undo()
      await d.settle()
      expect(styles()).toEqual(before)
      expect(await d.xml()).not.toContain('<w:pStyle ')
      d.ed.redo()
      await d.settle()
      expect(styles()).toEqual(before.map(() => 'Heading1'))
      d.close()
    })
  }

  test('a comment over all of it: the draft keeps its place, and marks every paragraph', async () => {
    for (const body of [letter, form]) {
      const d = await open(body)
      const range = d.ed.commentRange(selectAll(d))!
      d.ed.asked.keep([range])
      const { said, pids } = range
      // (typed before all of it: it is not the whole document any more)
      const { pa } = d.ed.all()!.a
      opInsert(d.ed, caret(pa), 'x')
      expect([range.said, range.pids]).toEqual([said, pids])
      opInsert(d.ed, caret(pa, 2), 'y')
      expect([range.said.length, range.pids]).toEqual([said.length + 1, pids])
      d.ed.undo()
      d.ed.undo()
      expect([range.said, range.pids]).toEqual([said, pids])
      expect(d.ed.markComment('c1', range)).toBe(true)
      const marked = d.st.blocks.flatMap((b: Block) => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks)) : [b])).flatMap((b: Block) => (b.t === 'p' ? b.runs.flatMap((r) => (r.t === 'text' && r.text ? [r.cm] : [])) : []))
      expect(marked.map(String)).toEqual(marked.map(() => 'c1'))
      d.close()
    }
  })

  test('section breaks stay', async () => {
    const sect = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr><w:r><w:t>end of one</w:t></w:r></w:p>'
    const d = await open(tbl('a') + sect + para('two') + tbl('b'))
    opDelete(d.ed, selectAll(d))
    await d.settle()
    expect((await d.xml()).match(/<w:sectPr/g)!.length).toBeGreaterThanOrEqual(1)
    const got = await shown(d)
    expect(got.filter((x) => typeof x !== 'string')).toEqual([])
    expect(got.join('')).toBe('')
    d.close()
  })
})

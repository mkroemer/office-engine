/** Formats, Delete and typing over a selection of cells, or of text and cells (#215) */
import { expect, test } from 'bun:test'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'
import { docxRoom } from './docx-room'
import { load, textOf } from './docx-table-harness'

const T = table([['a1', 'b1', 'c1'], ['a2', 'b2', 'c2']])
const body = para('top') + T + para('mid') + table([['d1', 'e1'], ['d2', 'e2']]) + para('bottom')
const range = (a: string, o: number, f: string, e: number): Sel => ({ a: { pa: a, o }, f: { pa: f, o: e } })
const all = (blocks: Block[]): Paragraph[] => blocks.flatMap((b) => (b.t === 'p' ? [b] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => all(c.blocks))) : []))
/** the text that is bold, one paragraph after the other */
const bold = (blocks: Block[]) => all(blocks).map((p) => p.runs.map((r) => (r.t === 'text' && r.s.b ? r.text : '')).join('')).filter(Boolean)
const shown = (blocks: Block[]) => blocks.map((b) => (b.t === 'p' ? textOf(b) : b.t === 'tbl' ? b.rows.map((r) => r.cells.map((c) => c.blocks.map((x) => (x.t === 'p' ? textOf(x) : '#')).join('/')).join('|')) : '§'))
const open = async (b = body) => load(await bareDocx(b))
const T2 = [['a1|b1|c1', 'a2|b2|c2'], ['d1|e1', 'd2|e2']]

const cases = [
  ['cells of a table', range('1.0.1.0', 1, '1.1.2.0', 1), ['b1', 'c1', 'b2', 'c2'], ['top', ['a1||', 'a2||'], 'mid', T2[1], 'bottom'], '1.0.1.0'],
  ['the same from the last to the first', range('1.1.2.0', 1, '1.0.1.0', 1), ['b1', 'c1', 'b2', 'c2'], ['top', ['a1||', 'a2||'], 'mid', T2[1], 'bottom'], '1.0.1.0'],
  ['from the one below to the right to the one above to the left', range('1.0.2.0', 0, '1.1.1.0', 0), ['b1', 'c1', 'b2', 'c2'], ['top', ['a1||', 'a2||'], 'mid', T2[1], 'bottom'], '1.0.1.0'],
  ['over a table', range('0', 1, '2', 1), ['op', 'a1', 'b1', 'c1', 'a2', 'b2', 'c2', 'm'], ['tid', T2[1], 'bottom'], '0'],
  ['into a table', range('0', 1, '1.0.1.0', 1), ['op', 'a1', 'b1'], ['t', ['||c1', 'a2|b2|c2'], 'mid', T2[1], 'bottom'], '0'],
  ['out of a table', range('1.1.1.0', 1, '2', 1), ['b2', 'c2', 'm'], ['top', ['a1|b1|c1', 'a2||'], 'id', T2[1], 'bottom'], '1.1.1.0'],
  ['from a table into the next', range('1.1.2.0', 1, '3.0.0.0', 1), ['c2', 'mid', 'd1'], ['top', ['a1|b1|c1', 'a2|b2|'], '', ['|e1', 'd2|e2'], 'bottom'], '1.1.2.0'],
  ['over one table into the next', range('0', 0, '3.0.0.0', 1), ['top', 'a1', 'b1', 'c1', 'a2', 'b2', 'c2', 'mid', 'd1'], ['', ['|e1', 'd2|e2'], 'bottom'], '0'],
] as const

for (const [name, sel, look, left, at] of cases) {
  test(`${name}: Bold goes to all of it, is off with the next press, and is saved`, async () => {
    const d = await open()
    d.ed.input.lastSel = sel
    expect(d.ed.state(sel)?.b).toBe(false)
    d.ed.toggle('b')
    await d.settle()
    expect(bold(d.blocks)).toEqual([...look])
    expect(d.ed.state(sel)?.b).toBe(true)
    const again = await d.reopen()
    expect(bold(again.blocks)).toEqual([...look])
    again.close()
    d.ed.toggle('b')
    await d.settle()
    expect(bold(d.blocks)).toEqual([])
    d.ed.undo()
    expect(bold(d.blocks)).toEqual([...look])
    d.ed.undo()
    expect(bold(d.blocks)).toEqual([])
    expect(d.ed.canUndo).toBe(false)
    d.close()
  })

  test(`${name}: Delete, one step of Undo`, async () => {
    const d = await open()
    const was = shown(d.blocks)
    opDelete(d.ed, sel)
    await d.settle()
    expect(shown(d.blocks)).toEqual(left as never)
    const again = await d.reopen()
    expect(shown(again.blocks)).toEqual(left as never)
    again.close()
    d.ed.undo()
    await d.settle()
    expect(shown(d.blocks)).toEqual(was)
    expect(d.ed.canUndo).toBe(false)
    d.ed.redo()
    await d.settle()
    expect(shown(d.blocks)).toEqual(left as never)
    d.close()
  })

  test(`${name}: what is typed stands where it began`, async () => {
    const d = await open()
    opInsert(d.ed, sel, 'X')
    await d.settle()
    const o = at === '0' ? sel.a.o : 0
    expect(textOf(d.ed.para(at)!)[o]).toBe('X')
    expect(JSON.stringify(shown(d.blocks)).replace('X', '')).toBe(JSON.stringify(left))
    d.close()
  })

  test(`${name}: several lines typed or pasted take its place, and nothing after it goes`, async () => {
    const [one, d] = [await open(), await open()]
    const was = shown(d.blocks)
    opInsert(one.ed, sel, 'X')
    await one.settle()
    opInsert(d.ed, sel, 'X\nY')
    await d.settle()
    // (as the one line, but that what follows it is a paragraph of its own)
    const lines = JSON.stringify(shown(one.blocks)).replace('X', at === '0' ? 'X","Y' : 'X/Y')
    expect(JSON.stringify(shown(d.blocks))).toBe(lines)
    const again = await d.reopen()
    expect(JSON.stringify(shown(again.blocks))).toBe(lines)
    again.close()
    while (d.ed.canUndo) d.ed.undo()
    await d.settle()
    expect(shown(d.blocks)).toEqual(was)
    for (const x of [one, d]) x.close()
  })
}

test('several lines over a table have the look of what they replace, as one line has', async () => {
  const red = '<w:p><w:r><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr><w:t>top</w:t></w:r></w:p>'
  for (const [text, want] of [['X', ['X']], ['X\nY', ['X', 'Y']]] as const) {
    const d = await open(red + T + para('mid'))
    opInsert(d.ed, range('0', 0, '2', 1), text)
    await d.settle()
    expect(bold(d.blocks)).toEqual([...want])
    expect(all(d.blocks).map(textOf).join()).toBe(want.join() + 'id')
    d.close()
  }
})

test('Enter in a block of code over a table takes away only what is selected', async () => {
  const styles = '<w:style w:type="paragraph" w:styleId="SourceCode"><w:name w:val="Source Code"/></w:style>'
  const d = await load(await bareDocx(para('one two', '<w:pStyle w:val="SourceCode"/>') + T + para('middle') + table([['d1']]) + para('bottom'), { styles }))
  const was = shown(d.blocks)
  opEnter(d.ed, range('0', 3, '2', 3))
  await d.settle()
  expect(shown(d.blocks)).toEqual(['one\ndle', ['d1'], 'bottom'])
  while (d.ed.canUndo) d.ed.undo()
  await d.settle()
  expect(shown(d.blocks)).toEqual(was)
  d.close()
})

test('a paragraph command goes to the same: alignment, a style, a list and back, an indent', async () => {
  const d = await open()
  const sel = range('0', 1, '1.0.1.0', 1)
  const of = (get: (p: Paragraph) => unknown) => all(d.blocks).filter((p) => get(p)).map(textOf)
  d.ed.input.lastSel = sel
  d.ed.setPara({ align: 'center' }, { align: 'center' })
  await d.settle()
  expect(of((p) => p.ps.align === 'center')).toEqual(['top', 'a1', 'b1'])
  d.ed.toggleList('bullet')
  await d.settle()
  expect(of((p) => p.lst)).toEqual(['top', 'a1', 'b1'])
  d.ed.toggleList('bullet')
  await d.settle()
  expect(of((p) => p.lst)).toEqual([])
  d.ed.indent(1)
  await d.settle()
  expect(of((p) => p.ps.indL)).toEqual(['top', 'a1', 'b1'])
  d.close()
})

test('a table right beside the one the selection begins in, and one right before its end, go with the text between', async () => {
  const one = (t: string) => table([[t]])
  const d = await open(table([['a', 'b']]) + one('x') + para('m') + para('n') + one('y') + table([['c', 'd']]) + para('z'))
  opInsert(d.ed, range('0.0.1.0', 0, '5.0.0.0', 1), 'X')
  await d.settle()
  expect(shown(d.blocks)).toEqual([['a|X'], '', ['|d'], 'z'])
  d.ed.undo(), d.ed.undo()
  expect(shown(d.blocks)).toEqual([['a|b'], ['x'], 'm', 'n', ['y'], ['c|d'], 'z'])
  // no text at all between them
  opDelete(d.ed, range('0.0.1.0', 0, '1.0.0.0', 1))
  await d.settle()
  expect(shown(d.blocks).slice(0, 3)).toEqual([['a|'], [''], 'm'])
  d.close()
})

test('empty cells take the command too; empty cells deleted are no step to undo', async () => {
  const d = await open(table([['', ''], ['', '']]) + para('x'))
  const sel = range('0.0.0.0', 0, '0.1.1.0', 0)
  opDelete(d.ed, sel)
  expect(d.ed.canUndo).toBe(false)
  d.ed.input.lastSel = sel
  d.ed.setPara({ align: 'center' }, { align: 'center' })
  await d.settle()
  expect(all(d.blocks).map((p) => p.ps.align ?? '')).toEqual(['center', 'center', 'center', 'center', ''])
  opEnter(d.ed, sel)
  await d.settle()
  expect(shown(d.blocks)).toEqual([['/|', '|'], 'x'])
  d.close()
})

test('a merged cell, and one with a table and several paragraphs in it', async () => {
  const cell = (inner: string, pr = '') => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${pr}</w:tcPr>${inner}</w:tc>`
  const t = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell(para('wide'), '<w:gridSpan w:val="2"/>')}</w:tr><w:tr>${cell(para('one') + para('two'))}${cell(table([['in']]) + para('after'))}</w:tr></w:tbl>`
  const d = await open(t + para('x'))
  const sel = range('0.0.0.0', 0, '0.1.0.0', 0)
  d.ed.input.lastSel = sel
  d.ed.toggle('b')
  expect(bold(d.blocks)).toEqual(['wide', 'one', 'two', 'after'])
  opDelete(d.ed, sel)
  await d.settle()
  expect(shown(d.blocks)).toEqual([['', '|'], 'x'])
  const again = await d.reopen()
  expect((again.blocks[0] as Table).rows[0].cells[0].colSpan).toBe(2)
  d.close(), again.close()
})

test('with changes tracked the text of the cells is struck out', async () => {
  const d = await open()
  d.ed.tracking = true
  opDelete(d.ed, range('0', 1, '1.0.1.0', 1))
  await d.settle()
  expect([...(await d.xml()).matchAll(/<w:delText[^>]*>([^<]*)/g)].map((m) => m[1])).toEqual(['op', 'a1', 'b1'])
  d.close()
})

for (const [name, sel, , left] of cases)
  test(`${name}, with changes tracked: accepted, it is as deleted; rejected, as it was`, async () => {
    const d = await open()
    const was = shown(d.blocks)
    d.ed.tracking = true
    opDelete(d.ed, sel)
    await d.settle()
    expect((await reviewed(d, true)).shows).toEqual(left as never)
    expect((await reviewed(d, false)).shows).toEqual(was)
    d.ed.undo()
    await d.settle()
    expect(shown(d.blocks)).toEqual(was)
    expect(await d.xml()).not.toMatch(/<w:(del|ins) /)
    expect(d.ed.canUndo).toBe(false)
    d.close()
  })

/** the document of the saved file with all that is suggested in it rejected, or accepted */
async function reviewed(d: Awaited<ReturnType<typeof open>>, accept: boolean) {
  const again = await d.reopen()
  await again.ed.reviewAll(accept)
  await again.settle()
  const xml = await again.xml()
  expect(xml).not.toMatch(/<w:(del|ins) /)
  again.close()
  return { shows: shown(again.blocks), xml }
}
const cell = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
const cells = (...inner: string[]) => `<w:tbl><w:tblPr/><w:tblGrid>${inner.map(() => '<w:gridCol w:w="2000"/>').join('')}</w:tblGrid><w:tr>${inner.map(cell).join('')}</w:tr></w:tbl>`

const between = table([['a', 'b']]) + para('p') + table([['BETWEEN']]) + para('q') + table([['c', 'd']]) + para('z')
for (const [name, sel, text, struck, tables] of [
  ['from a table over another into a third', range('0.0.0.0', 0, '4.0.0.0', 1), between, ['a', 'b', 'p', 'BETWEEN', 'q', 'c'], 2],
  ['tables side by side', range('0.0.1.0', 0, '2.0.0.0', 1), table([['a', 'b']]) + table([['BETWEEN']]) + table([['c', 'd']]) + para('z'), ['b', 'BETWEEN', 'c'], 2],
  ['from text to text, over a table', range('0', 1, '2', 1), body, ['op', 'a1', 'b1', 'c1', 'a2', 'b2', 'c2', 'm'], 1],
  ['from text over a table into the next', range('0', 1, '3.0.0.0', 1), body, ['op', 'a1', 'b1', 'c1', 'a2', 'b2', 'c2', 'mid', 'd1'], 1],
  ['over a section break', range('0.0.0.0', 0, '3', 1), table([['a', 'b']]) + '<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>s</w:t></w:r></w:p>' + para('zz'), ['a', 'b', 's', 'z'], 1],
  ['a cell with a table in it', range('0.0.0.0', 0, '1', 1), cells(para('x') + table([['in']]) + para('y'), para('b')) + para('zz'), ['x', 'y', 'b', 'z'], 1],
] as const)
  test(`with changes tracked nothing between the two ends leaves: ${name}`, async () => {
    for (const typed of ['', 'X']) {
      const d = await open(text)
      const was = shown(d.blocks)
      d.ed.tracking = true
      typed ? opInsert(d.ed, sel, typed) : opDelete(d.ed, sel)
      await d.settle()
      expect(JSON.stringify(shown(d.blocks)).replace('X', '')).toBe(JSON.stringify(was))
      expect([...(await d.xml()).matchAll(/<w:delText[^>]*>([^<]*)/g)].map((m) => m[1])).toEqual([...struck])
      expect((await reviewed(d, false)).shows).toEqual(was)
      // (accepted, the text is gone, and the tables all of which it took)
      const { shows, xml } = await reviewed(d, true)
      expect(shows.filter((x) => typeof x !== 'string').length).toBe(tables)
      for (const t of struck) if (t.length > 1) expect(xml).not.toContain(`>${t}<`)
      while (d.ed.canUndo) d.ed.undo()
      await d.settle()
      expect(shown(d.blocks)).toEqual(was)
      expect(await d.xml()).not.toContain('<w:del')
      d.close()
    }
  })

const HIDE = '<w:rPr><w:vanish/></w:rPr>'
const hidden = (t: string) => `<w:p><w:pPr>${HIDE}</w:pPr>${t && `<w:r>${HIDE}<w:t>${t}</w:t></w:r>`}</w:p>`
for (const [name, first] of [
  ['hidden text before the text of the cell', hidden('secret') + para('aaaa')],
  ['an empty paragraph with a hidden mark before it', hidden('') + para('aaaa')],
  ['hidden text and a table', hidden('secret') + table([['in']]) + para('aaaa')],
  ['hidden text alone', hidden('secret')],
  ['two hidden paragraphs, one of them empty', hidden('') + hidden('secret')],
  ['hidden text, and a style that hides', '<w:p><w:pPr><w:pStyle w:val="Hid"/></w:pPr><w:r><w:t>secret</w:t></w:r></w:p>'],
] as const)
  test(`what is typed is seen: ${name}`, async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="Hid"><w:name w:val="Hid"/><w:rPr><w:vanish/></w:rPr></w:style>'
    const last = first.split('</w:p>').length - 2 - (first.includes('<w:tbl>') ? 1 : 0)
    for (const [end, left] of [[`0.0.1.0`, 'zz'], ['1', 'z']] as const)
      for (const after of [false, true]) {
        const d = await load(await bareDocx(cells(first, para('b')) + para('zz'), { styles }))
        const sel = range(`0.0.0.${last}`, textOf(d.ed.para(`0.0.0.${last}`)!).length, end, 1)
        // (typed over it, and typed after Delete)
        if (after) {
          opDelete(d.ed, sel)
          await d.settle()
          opInsert(d.ed, range('0.0.0.0', 0, '0.0.0.0', 0), 'X')
        } else opInsert(d.ed, sel, 'X')
        await d.settle()
        const again = await d.reopen()
        // (the text of a hidden run is not read as text)
        for (const c of [d, again]) expect(shown(c.blocks)).toEqual([['X|'], left])
        again.close()
        while (d.ed.canUndo) d.ed.undo()
        await d.settle()
        expect((await d.xml()).includes('secret')).toBe(first.includes('secret'))
        d.close()
      }
  })

test('with changes tracked hidden text between is deleted too, from text to text', async () => {
  const d = await open(para('top') + cells(hidden('secret') + para('aaaa'), para('b')) + hidden('more') + para('zz'))
  d.ed.tracking = true
  opDelete(d.ed, range('0', 1, '3', 1))
  await d.settle()
  expect((await reviewed(d, false)).xml).toMatch(/secret.*more/)
  expect((await reviewed(d, true)).shows).toEqual(['tz'])
  expect((await reviewed(d, false)).shows).toEqual(['top', ['/aaaa|b'], '', 'zz'])
  d.close()
})

test('with changes tracked the hidden text of a cell is deleted too, and what is typed is seen', async () => {
  const d = await open(cells(hidden('secret') + para('aaaa'), para('b')) + para('zz'))
  d.ed.tracking = true
  opInsert(d.ed, range('0.0.0.1', 4, '0.0.1.0', 1), 'X')
  await d.settle()
  const again = await d.reopen()
  expect(textOf((again.blocks[0] as Table).rows[0].cells[0].blocks[1])).toContain('X')
  again.close()
  expect((await reviewed(d, false)).xml).toContain('secret')
  const { shows, xml } = await reviewed(d, true)
  expect(shows).toEqual([['X|'], 'zz'])
  expect(xml).not.toContain('secret')
  d.close()
})

test('an end at the start of a cell takes nothing of it, as with a paragraph', async () => {
  const d = await open()
  const line = range('0', 0, '1.0.0.0', 0)
  d.ed.input.lastSel = line
  d.ed.toggle('b')
  expect(bold(d.blocks)).toEqual(['top'])
  expect(d.ed.state(line)?.b).toBe(true)
  d.ed.undo()
  opDelete(d.ed, line)
  await d.settle()
  expect(shown(d.blocks)).toEqual(['', ...T2.slice(0, 1), 'mid', T2[1], 'bottom'])
  d.ed.undo()
  opInsert(d.ed, range('0', 1, '1.0.1.0', 0), 'X')
  await d.settle()
  expect(shown(d.blocks)).toEqual(['tX', ['|b1|c1', 'a2|b2|c2'], 'mid', T2[1], 'bottom'])
  d.ed.undo(), d.ed.undo()
  // (out of one table to the start of the next: the text between, no cell of that)
  opDelete(d.ed, range('1.1.2.0', 1, '3.0.0.0', 0))
  await d.settle()
  expect(shown(d.blocks)).toEqual(['top', ['a1|b1|c1', 'a2|b2|'], '', T2[1], 'bottom'])
  d.close()
})

test('in a room: what another person types beside it, or in a cell of it, stays', async () => {
  const { a, b, shows } = await docxRoom(body, shown)
  opDelete(a.ed, range('1.0.0.0', 0, '1.1.1.0', 0))
  opInsert(b.ed, range('1.0.2.0', 2, '1.0.2.0', 2), '!')
  opInsert(b.ed, range('1.1.1.0', 2, '1.1.1.0', 2), '?')
  expect(await shows()).toEqual(['top', ['||c1!', '|?|c2'], 'mid', T2[1], 'bottom'])
  a.ed.input.lastSel = range('0', 0, '3.0.0.0', 1)
  a.ed.toggle('b')
  opInsert(b.ed, range('2', 1, '2', 1), 'i')
  await shows()
  expect(bold(b.blocks)).toEqual(['top', 'c1!', '?', 'c2', 'mid', 'd1'])
  a.ed.undo()
  await shows()
  // (one that someone wrote in since keeps the look, as any paragraph does)
  expect(bold(b.blocks)).toEqual(['mid'])
})

test('in a room, with changes tracked and hidden text: both copies are the same, and so are the files', async () => {
  const { a, b, shows } = await docxRoom(cells(hidden('secret') + para('aaaa'), para('b')) + para('p') + table([['c']]) + para('q') + table([['d', 'e']]) + para('z'), shown)
  a.ed.tracking = true
  opDelete(a.ed, range('0.0.1.0', 0, '4.0.0.0', 1))
  opInsert(b.ed, range('2.0.0.0', 1, '2.0.0.0', 1), '!')
  expect(await shows()).toEqual([['/aaaa|b'], 'p', ['c!'], 'q', ['d|e'], 'z'])
  a.ed.tracking = false
  opInsert(a.ed, range('0.0.0.1', 4, '0.0.1.0', 1), 'X')
  opInsert(b.ed, range('5', 1, '5', 1), '?')
  expect(await shows()).toEqual([['X|'], 'p', ['c!'], 'q', ['d|e'], 'z?'])
})

/** a clipboard, which a move within the editor makes itself */
class Data {
  files = []
  private kept = new Map<string, string>()
  setData = (type: string, v: string) => void this.kept.set(type, v)
  getData = (type: string) => this.kept.get(type) ?? ''
}
const words = (blocks: Block[]) => all(blocks).map(textOf).filter(Boolean).join(' ').split(' ').filter(Boolean).sort()

for (const [name, sel, , left] of cases) {
  test(`${name}: cut and pasted below, or moved there, nothing is lost and nothing is there twice`, async () => {
    const own = globalThis.DataTransfer
    globalThis.DataTransfer = Data as unknown as typeof DataTransfer
    try {
      for (const way of ['cut', 'moved', 'cut, suggested', 'moved, suggested'] as const) {
        const d = await open(body + para('last'))
        const was = shown(d.blocks)
        d.ed.tracking = way.endsWith('suggested')
        const end = () => { const pa = String(d.blocks.length - 1); return { pa, o: textOf(d.ed.para(pa)!).length } }
        if (way.startsWith('cut')) {
          const data = new Data() as unknown as DataTransfer
          d.ed.copy(sel, data, true)
          if (!d.ed.tracking) expect(shown(d.blocks).slice(0, left.length)).toEqual(left as never)
          d.ed.pasteRich({ a: end(), f: end() }, data)
        } else (d.ed.input as unknown as { move(s: Sel, to: { pa: string; o: number }, copy: boolean): void }).move(sel, end(), false)
        await d.settle()
        if (d.ed.tracking) {
          expect(shown(d.blocks)).not.toEqual(was)
          d.ed.review(true, true)
          await d.settle()
        }
        const text = words(d.blocks).join('')
        expect([way, [...text].sort().join('')]).toEqual([way, [...[...'topmidbottomlast'], ...'a1b1c1a2b2c2d1e1d2e2'].sort().join('')])
        const again = await d.reopen()
        expect(shown(again.blocks)).toEqual(shown(d.blocks))
        again.close()
        while (d.ed.canUndo) d.ed.undo()
        expect(shown(d.blocks)).toEqual(was)
        d.close()
      }
    } finally {
      globalThis.DataTransfer = own
    }
  })
}

test('cut beside merged cells takes every cell to the clipboard that it empties; with a table in a cell nothing goes', async () => {
  const cell = (inner: string, pr = '') => `<w:tc><w:tcPr>${pr}</w:tcPr>${inner}</w:tc>`
  const down = (first: boolean) => cell(para(first ? 'c' : ''), `<w:vMerge${first ? ' w:val="restart"' : ''}/>`)
  const grid = (rows: string) => `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid>${rows}</w:tbl>`
  const row = (inner: string) => `<w:tr>${inner}</w:tr>`
  const cut = async (table: string, sel: Sel) => {
    const d = await open(para('top') + table + para('end'))
    const data = new Data() as unknown as DataTransfer
    d.ed.copy(sel, data, true)
    await d.settle()
    const left = shown(d.blocks)
    const pa = String(d.blocks.findIndex((b) => b.t === 'p' && textOf(b) === 'end'))
    d.ed.pasteRich({ a: { pa, o: 3 }, f: { pa, o: 3 } }, data)
    await d.settle()
    const all = words(d.blocks)
    d.close()
    return [left, all]
  }
  const merged = grid(row(cell(para('a')) + cell(para('b')) + down(true)) + row(cell(para('d')) + cell(para('e')) + down(false)))
  expect(await cut(merged, range('0', 0, '1.1.1.0', 1))).toEqual([['', ['||', '|'], 'end'], ['a', 'b', 'c', 'd', 'e', 'endtop']])
  const across = grid(row(cell(para('a'), '<w:gridSpan w:val="2"/>') + cell(para('b'))) + row(cell(para('d')) + cell(para('e')) + cell(para('f'))))
  expect(await cut(across, range('0', 0, '1.1.0.0', 1))).toEqual([['', ['|', '|e|f'], 'end'], ['a', 'b', 'd', 'e', 'endtop', 'f']])
  const nested = grid(row(cell(para('a')) + cell(table([['inner']]) + para('after')) + cell(para('z'))))
  const [left, after] = await cut(nested, range('0', 0, '1.0.1.1', 5))
  expect(left).toEqual(['top', ['a|#/after|z'], 'end'] as never)
  expect((after as string[]).filter((x) => /top/.test(x))).toHaveLength(2)
})

test('dropped behind what is moved, in its last paragraph; in a cell it takes: nothing', async () => {
  const own = globalThis.DataTransfer
  globalThis.DataTransfer = Data as unknown as typeof DataTransfer
  try {
    const move = async (sel: Sel, pa: string, o: number) => {
      const d = await open()
      ;(d.ed.input as unknown as { move(s: Sel, to: { pa: string; o: number }, copy: boolean): void }).move(sel, { pa, o }, false)
      await d.settle()
      const now = shown(d.blocks)
      d.close()
      return now
    }
    expect(await move(range('1.1.1.0', 1, '2', 1), '2', 2)).toEqual(['top', ['a1|b1|c1', 'a2||'], 'i', ['|b2|c2'], 'md', T2[1], 'bottom'] as never)
    const was = ['top', T2[0], 'mid', T2[1], 'bottom']
    expect(await move(range('0', 1, '1.0.1.0', 1), '1.0.1.0', 2)).toEqual(was as never)
    expect(await move(range('1.1.1.0', 1, '2', 1), '1.1.2.0', 1)).toEqual(was as never)
  } finally {
    globalThis.DataTransfer = own
  }
})

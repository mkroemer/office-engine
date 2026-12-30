/** A content control that shows its prompt no longer does once something else is in it, and that is not in the prompt's style (#297). */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Paragraph, Table } from '../src/core/docx/types'
import { opBackspace, opDelete, opInsert } from '../src/react/edit/input'
import type { RRun } from '../src/react/edit/rich'
import { wordPart } from './docx-builder'
import { clients, open, openBlob, p, run, sdt } from './docx-holds'

afterEach(() => clients.splice(0).forEach((c) => c.destroy()))

const GREY = '<w:rStyle w:val="PlaceholderText"/>'
const PR = '<w:id w:val="77"/><w:showingPlcHdr/><w:text/>'
const ASK = run('Click here', GREY)
const cell = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
const row = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`
/** what is in each control as saved: whether it says that this is its prompt, and the text, with ~ before what is in the prompt's style */
const read = (body: string) =>
  [...body.matchAll(/<w:sdtPr>(.*?)<\/w:sdtPr><w:sdtContent>(.*?)<\/w:sdtContent>/g)].map(
    ([, pr, inner]) =>
      (pr.includes('showingPlcHdr') ? 'prompt: ' : 'answer: ') +
      inner
        .split('</w:p>')
        .slice(0, inner.includes('<w:p>') ? -1 : 1)
        .map((x) => [...x.matchAll(/<w:r>(.*?)<\/w:r>/g)].map((r) => (r[1].includes('PlaceholderText') ? '~' : '') + r[1].replace(/<[^>]*>/g, '')).join(''))
        .join(' | '),
  )
type Doc = Awaited<ReturnType<typeof open>>
const saved = async (d: Doc) => read((await d.save()).body)
const alone = () => open(p(run('Name: ')) + sdt(PR, p(ASK)) + p(run('end')))
const at = (pa: string, a: number, b = a) => ({ a: { pa, o: a }, f: { pa, o: b } })

describe('a control that is a paragraph of its own', () => {
  test('typed over, or emptied and typed in', async () => {
    const d = await alone()
    expect(await saved(d)).toEqual(['prompt: ~Click here'])
    await d.type('John', 0, 10, 1)
    expect(await saved(d)).toEqual(['answer: John'])
    const e = await alone()
    await e.erase(0, 10, 1)
    expect(await saved(e)).toEqual(['answer: '])
    await e.type('J', 0, 0, 1)
    await e.type('ohn', 1, 1, 1)
    expect(await saved(e)).toEqual(['answer: John'])
    // (its mark too: what is typed there later starts from it)
    expect((await e.save()).body).not.toContain('PlaceholderText')
  })

  test('typed into, and that taken back; undo and redo', async () => {
    const d = await alone()
    await d.type('!', 10, 10, 1)
    expect(await saved(d)).toEqual(['answer: Click here!'])
    opBackspace(d.ed, d.sel(11, 11, 1))
    await d.settle()
    expect(await saved(d)).toEqual(['prompt: ~Click here'])
    await d.type('John', 0, 10, 1)
    d.ed.undo()
    await d.settle()
    expect(await saved(d)).toEqual(['prompt: ~Click here'])
    d.ed.redo()
    await d.settle()
    expect(await saved(d)).toEqual(['answer: John'])
  })

  test('an edit beside it, and bold on it, leave the prompt', async () => {
    const d = await alone()
    await d.type('Q', 0)
    d.ed.input.sel = () => d.sel(0, 10, 1)
    d.ed.format({ b: true }, { b: true })
    await d.settle()
    expect(await saved(d)).toEqual(['prompt: ~Click here'])
    expect((await d.save()).body).toContain('<w:b/>')
  })

  test('split by Enter; an empty paragraph before or after it is no answer; joined to the paragraph before', async () => {
    const d = await alone()
    await d.enter(5, 1)
    expect(await saved(d)).toEqual(['answer: Click |  here'])
    const e = await alone()
    await e.enter(0, 1)
    expect(await saved(e)).toEqual(['prompt:  | ~Click here'])
    await e.type('J', 0, 0, 1)
    expect(await saved(e)).toEqual(['answer: J | ~Click here'])
    const f = await alone()
    await f.enter(10, 1)
    expect(await saved(f)).toEqual(['prompt: ~Click here | '])
    const g = await alone()
    opDelete(g.ed, { a: { pa: '0', o: 5 }, f: { pa: '1', o: 6 } })
    await g.settle()
    const { body } = await g.save()
    expect(body).not.toContain('PlaceholderText')
    expect(body.replace(/<\/w:p>/g, '|').replace(/<[^>]*>/g, '')).toBe('Name:here|end|')
  })

  test('a prompt of two paragraphs', async () => {
    const d = await open(sdt(PR, p(run('Name', GREY)) + p(run('and town', GREY))) + p(run('end')))
    await d.type('?', 8, 8, 1)
    expect(await saved(d)).toEqual(['answer: ~Name | and town?'])
  })

  test('one with another in its line: each is asked on its own', async () => {
    const d = await open(sdt(PR, p(run('Name ', GREY), sdt(PR, run('of the town', GREY)))) + p(run('end')))
    /** the marks of a prompt, and the text with ~ before what is in its style */
    const text = async () => {
      const { body } = await d.save()
      return `${body.split('showingPlcHdr').length - 1} ${[...body.matchAll(/<w:r>(.*?)<\/w:r>/g)].map((r) => (r[1].includes('PlaceholderText') ? '~' : '') + r[1].replace(/<[^>]*>/g, '')).join('')}`
    }
    expect(await text()).toBe('2 ~Name ~of the townend')
    await d.type('My ', 0)
    expect(await text()).toBe('1 My Name ~of the townend')
    await d.type('X', 8, 19)
    expect(await text()).toBe('0 My Name Xend')
  })

  test('with changes tracked: the deleted prompt looks as it did', async () => {
    const d = await alone()
    d.ed.setTracking(true)
    await d.type('John', 0, 10, 1)
    expect(await saved(d)).toEqual(['answer: ~Click hereJohn'])
    d.ed.review(false, true)
    await d.settle()
    expect(await saved(d)).toEqual(['prompt: ~Click here'])
  })
})

describe('in a table', () => {
  const doc = () => open(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${row(cell(p(run('A'))), sdt(PR, cell(p(ASK))))}${row(cell(p(run('B'))), cell(sdt(PR, p(ASK))))}</w:tbl>${p(run('end'))}`)

  test('a control around a cell, and one in a cell', async () => {
    const d = await doc()
    opInsert(d.ed, at('0.0.1.0', 0, 10), 'John')
    await d.settle()
    expect(await saved(d)).toEqual(['answer: John', 'prompt: ~Click here'])
    opInsert(d.ed, at('0.1.1.0', 0, 10), 'Rome')
    await d.settle()
    expect(await saved(d)).toEqual(['answer: John', 'answer: Rome'])
  })

  test('the same once the table is written again: a row is added', async () => {
    const d = await doc()
    opInsert(d.ed, at('0.0.1.0', 0, 10), 'John')
    await d.settle()
    d.ed.input.sel = () => at('0.0.0.0', 0)
    d.ed.tableOp('rowBelow')
    await d.settle()
    expect((d.st.blocks[0] as Table).rows).toHaveLength(3)
    expect(await saved(d)).toEqual(['answer: John', 'prompt: ~Click here'])
  })
})

describe('a table written again, the prompt as it was', () => {
  const marks = async (d: Doc) => (await d.save()).body.split('showingPlcHdr').length - 1
  const table = (n: number, rows: string) => `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(n)}</w:tblGrid>${rows}</w:tbl>`
  const act = async (d: Doc, pa: string, op: Parameters<Doc['ed']['tableOp']>[0]) => {
    d.ed.input.sel = () => at(pa, 0)
    d.ed.tableOp(op)
    await d.settle()
  }

  test('a control around a row: another column goes, one comes; not without the prompt', async () => {
    const make = () => open(table(3, sdt(PR, row(cell(p(run('A'))), cell(p(ASK)), cell(p(run('C'))))) + row(cell(p(run('D'))), cell(p(run('E'))), cell(p(run('F'))))) + p(run('end')))
    const d = await make()
    await act(d, '0.0.0.0', 'delCol')
    expect(await marks(d)).toBe(1)
    d.ed.undo()
    await d.settle()
    expect(await marks(d)).toBe(1)
    await act(d, '0.0.0.0', 'colLeft')
    expect(await marks(d)).toBe(1)
    // (what is typed in another cell of the row is not said to the prompt)
    opInsert(d.ed, at('0.0.3.0', 1), 'x')
    await d.settle()
    expect(await marks(d)).toBe(1)
    await act(d, '0.0.2.0', 'delCol')
    expect(await marks(d)).toBe(0)
  })

  test('a control with its prompt, a table and more text: a row is added to the outer table', async () => {
    const d = await open(table(2, row(cell(p(run('A'))), cell(sdt(PR, p(ASK) + table(1, row(cell(p(run('n'))))) + p(run('more')))))) + p(run('end')))
    await act(d, '0.0.0.0', 'rowBelow')
    expect(await marks(d)).toBe(1)
    await act(d, '0.0.0.0', 'delCol')
    expect(await marks(d)).toBe(1)
    opInsert(d.ed, at('0.0.0.0', 0, 10), 'John')
    await d.settle()
    expect(await marks(d)).toBe(0)
  })

  test('a control around a table: the column with the prompt goes, or the other one', async () => {
    const make = () => open(sdt(PR, table(2, row(cell(p(run('A'))), cell(p(ASK)))) + p(run('x'))) + p(run('end')))
    const d = await make()
    await act(d, '0.0.0.0', 'delCol')
    expect(await marks(d)).toBe(1)
    const e = await make()
    await act(e, '0.0.1.0', 'delCol')
    expect(await marks(e)).toBe(0)
  })
})

describe('a control in a line', () => {
  test('a letter typed into the prompt takes its style from all of it', async () => {
    const d = await open(p(run('x '), sdt(PR, ASK), run(' y')))
    await d.type('J', 5)
    expect(await saved(d)).toEqual(['answer: CliJck here'])
  })

  test('all of its paragraph: typed over, or emptied and typed in', async () => {
    const d = await open(p(sdt(PR, ASK)))
    await d.over('Click here', 'John')
    expect(await saved(d)).toEqual(['answer: John'])
    const e = await open(p(sdt(PR, ASK)))
    await e.erase(0, 10)
    await e.type('J', 0)
    await e.type('ohn', 1)
    expect(await saved(e)).toEqual(['answer: John'])
    expect((await e.save()).body).not.toContain('PlaceholderText')
  })
})

test('the style is known by its name where Word gave it another id, and the answer is shown in the text colour', async () => {
  const styles = wordPart('styles', '<w:style w:type="character" w:styleId="Platzhaltertext"><w:name w:val="Placeholder Text"/><w:rPr><w:color w:val="808080"/></w:rPr></w:style><w:style w:type="character" w:styleId="Rot"><w:name w:val="Rot"/><w:rPr><w:color w:val="FF0000"/></w:rPr></w:style>')
  const color = (d: Doc) => ((d.st.blocks[0] as Paragraph).runs[0] as RRun & { s: { color?: string } }).s.color
  const make = async (id: string) => open(sdt(PR, p(run('Click here', `<w:rStyle w:val="${id}"/>`))) + p(run('end')), { files: { 'word/styles.xml': styles } })
  const d = await make('Platzhaltertext')
  expect(color(d)).toBe('#808080')
  await d.type('John', 0, 10)
  expect(color(d)).toBeUndefined()
  const again = await openBlob((await d.client.call('save')) as Blob)
  expect(color(again)).toBeUndefined()
  // (a prompt in another style: the answer is not in the prompt's look either, whatever that is: ISO 29500-1, 17.5.2.27)
  const e = await make('Rot')
  await e.type('John', 0, 10)
  expect(color(e)).toBeUndefined()
  expect(color(await openBlob((await e.client.call('save')) as Blob))).toBeUndefined()
})

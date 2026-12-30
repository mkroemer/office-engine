/** cells pasted into a table fill its cells (#340) */
import { describe, expect, test } from 'bun:test'
import type { Block, Paragraph, Table, TableCell } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { fillCells, gridOf, mergeCells, newTable, tableOfCells, type CellSeed } from '../src/react/docx/tables'
import { bareDocx, para as docxPara, table } from './docx-builder'

let pid = 5_000_000
const para = (text = ''): Paragraph => ({ t: 'p', ps: {}, runs: text ? [{ t: 'text', text, s: {} }] : [], pid: pid++ })
const mk = () => para()
const textOf = (b: Block) => (b.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? r.text : r.t === 'box' ? '□' : '·')).join('') : `[${b.t}]`)
const said = (t: Table) => t.rows.map((r) => r.cells.map((c) => c.blocks.map(textOf).join('/')).join('|')).join(';')

/** a table with "r.c" in every cell */
function grid(rows: number, cols: number): Table {
  const t = newTable(rows, cols, 300, mk)
  t.rows.forEach((row, ri) => row.cells.forEach((c, ci) => (c.blocks = [para(`${ri}.${ci}`)])))
  return t
}
const seed = (text: string, colSpan = 1, rowSpan = 1): CellSeed => ({ blocks: text ? [para(text)] : [], colSpan, rowSpan })
const put = (_: TableCell, blocks: Block[]) => (blocks.length ? blocks : [para()])
const fill = (t: Table, r: number, g: number, ...rows: (string | CellSeed)[][]) => fillCells(t, r, g, rows.map((x) => x.map((c) => (typeof c === 'string' ? seed(c) : c))), mk, put)

describe('a block of cells put in a table', () => {
  test('takes the place of its cells; the others are the same objects', () => {
    const t = grid(3, 3)
    const f = fill(t, 1, 1, ['a', ''], ['b', 'c'])!
    expect(said(f.t)).toBe('0.0|0.1|0.2;1.0|a|;2.0|b|c')
    expect(f.at).toEqual([2, 2])
    expect(f.t.rows[0]).toBe(t.rows[0])
    expect(f.t.rows[1].cells[0]).toBe(t.rows[1].cells[0])
    expect(said(t)).toBe('0.0|0.1|0.2;1.0|1.1|1.2;2.0|2.1|2.2')
  })

  test('rows and columns are added for what does not fit; the table keeps its width', () => {
    const f = fill(grid(2, 2), 1, 1, ['a', 'b'], ['c', 'd'], ['e'])!
    expect(said(f.t)).toBe('0.0|0.1|;1.0|a|b;|c|d;|e|')
    expect(f.t.cols.reduce((a, b) => a + b, 0)).toBeCloseTo(300, 0)
    expect(gridOf(f.t).cells.length).toBe(12)
    expect(fill(grid(1, 2), 0, 1, Array(63).fill('x'))).toBeNull()
    expect(fill(grid(1, 2), 0, 0, [])).toBeNull()
  })

  test('merged cells: all that lands in one is in it, the places a pasted one covers are emptied', () => {
    const t = mergeCells(grid(3, 3), { r0: 0, g0: 0, r1: 1, g1: 1 })!
    expect(said(fill(t, 0, 0, ['a', 'b', 'c'], ['d', '', 'f'], ['g', 'h', 'i'])!.t)).toBe('a/b/d|c;f;g|h|i')
    // (from the row before the last: the merged cell does not reach the rows added)
    const low = mergeCells(grid(2, 3), { r0: 0, g0: 1, r1: 1, g1: 1 })!
    expect(said(fill(low, 1, 2, ['a'], ['b'])!.t)).toBe('0.0|0.1/1.1|0.2;1.0|a;||b')
    expect(said(fill(grid(3, 3), 0, 0, [seed('a', 2, 2), 'b'], ['c'], ['d', 'e', 'f'])!.t)).toBe('a||b;||c;d|e|f')
  })

  test('where a row has no cell, the one beside it takes the text', () => {
    const t = grid(2, 3)
    t.rows[1] = { ...t.rows[1], before: 1, cells: t.rows[1].cells.slice(1) }
    expect(said(fill(t, 0, 0, ['a', 'b', 'c'], ['d', 'e', 'f'])!.t)).toBe('a|b|c;d/e|f')
    const short = grid(2, 3)
    short.rows[1].cells.pop()
    expect(said(fill(short, 0, 1, ['a', 'b'], ['c', 'd'])!.t)).toBe('0.0|a|b;1.0|c/d')
  })
})

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  return { client, st, ed }
}
type Doc = Awaited<ReturnType<typeof load>>
const tableIn = (d: Doc) => d.st.blocks.find((b): b is Table => b.t === 'tbl')!
const idle = async (d: Doc) => {
  do await new Promise((r) => setTimeout(r, 2))
  while (d.ed.busy)
}
async function paste(d: Doc, pa: string, html: string) {
  d.ed.pasteRich({ a: { pa, o: 0 }, f: { pa, o: 0 } }, { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
  await idle(d)
}
/** what the saved file has, read again */
async function saved(d: Doc) {
  const re = await load(await d.client.call('save'))
  const t = tableIn(re)
  re.client.destroy()
  return t
}

describe('a paste into a table of a document', () => {
  test('is saved as it is shown; undone, the file has what it had; the paragraphs keep their cell’s properties', async () => {
    const d = await load(await bareDocx(docxPara('top') + table([['A', 'B'], ['C', 'D']]).replace(docxPara('B'), docxPara('B', '<w:jc w:val="right"/>')) + docxPara('end')))
    const was = said(tableIn(d))
    await paste(d, '1.0.0.0', '<table><tr><td>1</td><td><b>2</b></td></tr><tr><td><a href="https://example.com/">3</a></td><td>4<br>5</td></tr><tr><td>6</td></tr></table>')
    const now = '1|2;3|4/5;6|'
    expect(said(tableIn(d)).replace('\n', '/')).toBe(now)
    const t = await saved(d)
    expect(said(t).replace('\n', '/')).toBe(now)
    const two = t.rows[0].cells[1].blocks[0] as Paragraph
    expect(two.ps.align).toBe('right')
    expect(two.runs.map((r) => (r.t === 'text' ? [r.text, r.s.b] : []))).toEqual([['2', true]])
    expect((t.rows[1].cells[0].blocks[0] as Paragraph).runs.map((r) => (r.t === 'text' ? r.href : ''))).toEqual(['https://example.com/'])
    expect(d.ed.canUndo).toBe(true)
    d.ed.undo()
    expect(d.ed.canUndo).toBe(false)
    await idle(d)
    expect(said(tableIn(d))).toBe(was)
    expect(said(await saved(d))).toBe(was)
    d.ed.redo()
    await idle(d)
    expect(said(await saved(d)).replace('\n', '/')).toBe(now)
    d.client.destroy()
  })

  test('random pastes, merges and undos: the file has what is shown', async () => {
    let s = 7
    const rnd = (n: number) => (s = (s * 48271) % 2147483647) % n
    for (let round = 0; round < 6; round++) {
      const d = await load(await bareDocx(docxPara('top') + table([['A', 'B', 'C'], ['D', 'E', 'F'], ['G', 'H', 'I']]) + docxPara('end')))
      for (let k = 0; k < 8; k++) {
        const t = tableIn(d)
        const cells = t.rows.flatMap((r, ri) => r.cells.map((_, ci) => `1.${ri}.${ci}.0`))
        const [a, b] = [cells[rnd(cells.length)], cells[rnd(cells.length)]]
        const what = rnd(5)
        if (what < 3) await paste(d, a, `<table>${Array.from({ length: 1 + rnd(3) }, (_, r) => `<tr>${Array.from({ length: 1 + rnd(3) }, (_, c) => `<td${rnd(5) ? '' : ' colspan="2"'}${rnd(5) ? '' : ' rowspan="2"'}>${rnd(4) ? `${k}${r}${c}` : ''}</td>`).join('')}</tr>`).join('')}</table>`)
        else if (what === 3) {
          d.ed.input.lastSel = { a: { pa: a, o: 0 }, f: { pa: b, o: 0 } }
          d.ed.mergeCells()
        } else d.ed.undo()
        await idle(d)
        expect(said(await saved(d))).toBe(said(tableIn(d)))
      }
      while (d.ed.canUndo) d.ed.undo()
      await idle(d)
      expect(said(await saved(d))).toBe('A|B|C;D|E|F;G|H|I')
      d.client.destroy()
    }
  }, 30_000)

  test('a table that holds text that is read only is not filled: the cells are text, as before', async () => {
    const field = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>TOC</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
    const d = await load(await bareDocx(docxPara('top') + table([['A', 'B']]).replace(docxPara('B'), field) + docxPara('end')))
    await paste(d, '1.0.0.0', '<table><tr><td>1</td><td>2</td></tr></table>')
    expect(said(tableIn(d))).toBe('1\t2A|···one/two·')
    d.client.destroy()
  })

  const NESTED = `<w:tc><w:tcPr/>${docxPara('in')}${table([['n']])}${docxPara('out')}</w:tc>`
  const cellXml = (text: string) => `<w:tc>${docxPara(text)}</w:tc>`

  test('a cell that holds a table is not filled: the cells are text, and the table stays', async () => {
    for (const tracking of [false, true])
      for (const at of ['1.0.0.0', '1.0.1.0']) {
        const d = await load(await bareDocx(docxPara('top') + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cellXml('A')}${NESTED}</w:tr><w:tr>${cellXml('C')}${cellXml('D')}</w:tr></w:tbl>` + docxPara('end')))
        expect(said(tableIn(d))).toBe('A|in/[tbl]/out;C|D')
        d.ed.tracking = tracking
        await paste(d, at, '<table><tr><td>1</td><td>2</td></tr></table>')
        const now = at === '1.0.0.0' ? '1\t2A|in/[tbl]/out;C|D' : 'A|1\t2in/[tbl]/out;C|D'
        expect(said(tableIn(d))).toBe(now)
        expect(said(await saved(d))).toBe(now)
        // (beside it they go into their cells)
        await paste(d, '1.1.0.0', '<table><tr><td>1</td><td>2</td></tr></table>')
        expect(said(tableIn(d)).split(';')[1]).toBe(tracking ? 'C1|D2' : '1|2')
        d.client.destroy()
      }
  })

  test('where only tracked changes are taken: cells fill cells, with rows and columns more (#296)', async () => {
    const at = async (pa: string, html: string, tbl = table([['A', 'B'], ['C', 'D']]), was = 'A|B;C|D') => {
      const d = await load(await bareDocx(docxPara('top') + tbl + docxPara('end')))
      d.ed.tracking = d.ed.tracksOnly = true
      await paste(d, pa, `<table>${html}</table>`)
      const now = said(await saved(d))
      // (and all of it can be taken back)
      d.ed.tracksOnly = false
      d.ed.review(false, true)
      await idle(d)
      expect(said(await saved(d))).toBe(was)
      d.client.destroy()
      return now
    }
    expect(await at('1.0.0.0', '<tr><td>1</td><td>2</td></tr>')).toBe('A1|B2;C|D')
    expect(await at('1.1.0.0', '<tr><td>1</td><td>2</td></tr><tr><td>3</td><td>4</td></tr>')).toBe('A|B;C1|D2;3|4')
    expect(await at('1.0.0.0', '<tr><td colspan="2">1</td></tr><tr><td>3</td><td>4</td></tr>')).toBe('A1|B;C3|D4')
    // (B goes on in a hidden row below: a row put in between would make it higher, which is no tracked change)
    const c = (x: string, pr = '') => `<w:tc><w:tcPr>${pr}</w:tcPr>${docxPara(x)}</w:tc>`
    const high = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${c('A')}${c('B', '<w:vMerge w:val="restart"/>')}</w:tr><w:tr><w:trPr><w:hidden/></w:trPr>${c('H')}${c('', '<w:vMerge/>')}</w:tr></w:tbl>`
    expect(await at('1.0.0.0', '<tr><td>1</td></tr><tr><td>3</td></tr>', high, 'A|B;H')).toBe('A1|B;H;3|')
  })

  /** what `copy` (or a cut) of the cells from `a` to `b` puts on the clipboard */
  function take(d: Doc, a: string, b: string, cut = false) {
    const got: Record<string, string> = {}
    const last = d.ed.para(b)!
    const done = d.ed.copy({ a: { pa: a, o: 0 }, f: { pa: b, o: last.runs.reduce((n, r) => n + (r.t === 'text' ? r.text.length : 1), 0) } }, { setData: (t: string, v: string) => (got[t] = v) } as unknown as DataTransfer, cut)
    return { done, html: got['text/html'] ?? '', text: got['text/plain'] ?? '' }
  }
  const nine = () => bareDocx(docxPara('top') + table([['A1', 'B1', 'C1'], ['A2', 'B2', 'C2'], ['A3', 'B3', 'C3']]) + docxPara('mid') + table([['z', 'z', 'z'], ['z', 'z', 'z'], ['z', 'z', 'z']]) + docxPara('end'))

  test('cells copied in the editor: the selected ones and no others, dragged either way', async () => {
    const d = await load(await nine())
    for (const [a, b] of [['1.0.1.0', '1.2.1.0'], ['1.2.1.0', '1.0.1.0']]) {
      const c = take(d, a, b)
      expect(c.done).toBe(true)
      expect(c.text).toBe('B1\nB2\nB3')
      await paste(d, '3.0.1.0', c.html)
      expect(said(d.st.blocks[3] as Table)).toBe('z|B1|z;z|B2|z;z|B3|z')
      d.ed.undo()
      await idle(d)
      expect(said(d.st.blocks[3] as Table)).toBe('z|z|z;z|z|z;z|z|z')
    }
    expect(take(d, '1.0.1.0', '1.1.2.0').text).toBe('B1\tC1\nB2\tC2')
    // (one cell is its text, as before)
    expect(take(d, '1.0.1.0', '1.0.1.0').html).not.toContain('<table')
    d.client.destroy()
  })

  test('merged cells, paragraphs, fills and lines go with them', async () => {
    const d = await load(await nine())
    d.ed.input.lastSel = { a: { pa: '1.0.1.0', o: 0 }, f: { pa: '1.1.2.0', o: 0 } }
    d.ed.mergeCells()
    d.ed.input.lastSel = { a: { pa: '1.2.1.0', o: 0 }, f: { pa: '1.2.1.0', o: 0 } }
    d.ed.setCellShade('#FFFF00')
    await idle(d)
    expect(said(tableIn(d))).toBe('A1|B1/C1/B2/C2;A2;A3|B3|C3')
    // (from the last row up to the merged cell: all of it)
    const c = take(d, '1.2.1.0', '1.0.1.0')
    expect(c.html).toMatch(/<td colspan="2" rowspan="2"[^>]*><p[^>]*>B1<\/p><p[^>]*>C1<\/p>/)
    expect(c.html).toMatch(/<td bgcolor="#FFFF00"[^>]*>B3<\/td>/i)
    expect(c.html).not.toContain('A1')
    expect(c.text).toBe('B1 C1 B2 C2\t\n\t\nB3\tC3')
    await paste(d, '3.0.0.0', c.html)
    expect(said(d.st.blocks[3] as Table)).toBe('B1/C1/B2/C2||z;||z;B3|C3|z')
    // (the fill was the cell's: it is not a mark on its text)
    expect((d.st.blocks[3] as Table).rows[2].cells[0].blocks.flatMap((b) => (b as Paragraph).runs.map((r) => (r.t === 'text' ? [r.text, r.s.hl, r.s.shd] : [])))).toEqual([['B3', undefined, undefined]])
    d.client.destroy()
  })

  test('the columns a row leaves out are kept in the copy', () => {
    const t = grid(3, 4)
    t.rows[1] = { ...t.rows[1], before: 2, cells: t.rows[1].cells.slice(2) }
    const s = tableOfCells(t, { r0: 0, g0: 1, r1: 1, g1: 2 })
    expect(said(s)).toBe('0.1|0.2;1.2')
    expect(s.rows.map((r) => r.before ?? 0)).toEqual([0, 1])
    expect(s.cols.length).toBe(2)
    expect(said(t)).toBe('0.0|0.1|0.2|0.3;1.2|1.3;2.0|2.1|2.2|2.3')
  })

  test('a cut takes their text away in one step; tracked, it stays as deleted', async () => {
    const d = await load(await nine())
    const c = take(d, '1.0.1.0', '1.1.2.0', true)
    expect(c.text).toBe('B1\tC1\nB2\tC2')
    expect(said(tableIn(d))).toBe('A1||;A2||;A3|B3|C3')
    await idle(d)
    expect(said(await saved(d))).toBe('A1||;A2||;A3|B3|C3')
    // (cells with nothing in them: nothing to undo)
    take(d, '1.0.1.0', '1.1.2.0', true)
    d.ed.undo()
    expect(d.ed.canUndo).toBe(false)
    await idle(d)
    expect(said(await saved(d))).toBe('A1|B1|C1;A2|B2|C2;A3|B3|C3')
    d.ed.tracking = true
    take(d, '1.0.1.0', '1.1.1.0', true)
    await idle(d)
    const t = await saved(d)
    expect(t.rows.map((r) => (r.cells[1].blocks[0] as Paragraph).runs.map((r) => (r.t === 'text' ? [r.text, r.tc?.k] : [])))).toEqual([[['B1', 'del']], [['B2', 'del']], [['B3', undefined]]])
    d.client.destroy()
  })

  test('a cut leaves cells alone where one holds what the clipboard has not', async () => {
    const d = await load(await bareDocx(docxPara('top') + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cellXml('A')}${NESTED}</w:tr><w:tr>${cellXml('C')}${cellXml('D')}</w:tr></w:tbl>` + docxPara('end')))
    const was = said(tableIn(d))
    const c = take(d, '1.0.0.0', '1.0.1.0', true)
    expect(c.done).toBe(true)
    expect(c.html).toContain('>A</td>')
    expect(said(tableIn(d))).toBe(was)
    expect(d.ed.canUndo).toBe(false)
    // (the table in the cell is not in the way of the cells of another row)
    take(d, '1.1.0.0', '1.1.1.0', true)
    await idle(d)
    expect(said(await saved(d))).toBe('A|in/[tbl]/out;|')
    d.client.destroy()
  })
})

describe('cells pasted with changes tracked, accepted and rejected', () => {
  const cell = (...ps: string[]) => `<w:tc><w:tcPr/>${ps.join('')}</w:tc>`
  const body = () =>
    docxPara('top') +
    `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(docxPara('same'), docxPara('two', '<w:jc w:val="center"/>'))}${cell(docxPara('', '<w:jc w:val="right"/>'))}</w:tr><w:tr>${cell(docxPara('old', '<w:jc w:val="right"/>'))}${cell(docxPara('kept'))}</w:tr></w:tbl>` +
    docxPara('end')
  /** the file's tables and paragraphs: the text and alignment of each */
  const read = async (d: Doc) =>
    (await (await ZipArchive.open(new BlobSource(await d.client.call('save')))).text('word/document.xml'))
      .split(/<\/w:p>/)
      .slice(0, -1)
      .map((x) => (x.includes('<w:tc>') ? '# ' : '') + (/<w:jc w:val="(\w+)"/.exec(x)?.[1] ?? '') + ':' + [...x.matchAll(/<w:(?:t|delText)(?: [^>]*)?>([^<]*)</g)].map((m) => m[1]).join(''))

  // the same text as a cell held, more lines than it had, fewer, and an empty cell
  const pastes = ['<table><tr><td>same</td><td>new</td></tr></table>', '<table><tr><td><p>a</p><p>b</p><p>c</p></td><td>x</td></tr><tr><td></td><td>y</td></tr></table>', '<table><tr><td>one</td></tr><tr><td><p>p</p><p>q</p></td></tr></table>']

  for (const [n, html] of pastes.entries()) {
    test(`paste ${n + 1}: all at once and one at a time`, async () => {
      const off = await load(await bareDocx(body()))
      const original = await read(off)
      await paste(off, '1.0.0.0', html)
      await idle(off)
      const pasted = await read(off)
      const on = await load(await bareDocx(body()))
      on.ed.tracking = true
      await paste(on, '1.0.0.0', html)
      await idle(on)
      const file = await on.client.call('save')
      for (const accept of [true, false]) {
        for (const all of [true, false]) {
          const d = await load(file)
          if (all) d.ed.review(accept, true)
          else {
            for (let i = 0; i < 40 && d.ed.changeCount(); i++) {
              const top = { pa: '0', o: 0 }
              d.ed.input.lastSel = { a: top, f: top }
              d.ed.gotoChange(1)
              d.ed.input.lastSel = d.ed.pendingSel ?? d.ed.input.lastSel
              d.ed.review(accept)
              await idle(d)
            }
          }
          await idle(d)
          expect(d.ed.changeCount()).toBe(0)
          expect([accept, all, await read(d)]).toEqual([accept, all, accept ? pasted : original])
          d.client.destroy()
        }
      }
      off.client.destroy()
      on.client.destroy()
    })
  }
})

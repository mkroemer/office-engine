import { afterEach, describe, expect, test } from 'bun:test'
import { DocumentClient } from '../src/core/worker/client'
import type { Block, Paragraph, Table, TableCell } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { docxHost, docxWritten } from '../src/collab/docx-host'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { gapsOf, gridOf, unmergeCell } from '../src/react/docx/tables'
import { docxBodyHtml, docxToText } from '../src/react/file/text'
import { bareDocx, para, table } from './docx-builder'

const clients: DocumentClient[] = []
afterEach(() => {
  for (const client of clients.splice(0)) client.destroy()
})

async function open(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const { editor: ed, st } = await docxHost(client)
  return { client, ed, st }
}
type Doc = Awaited<ReturnType<typeof open>>

const file = (body: string) => bareDocx(para('top') + body + para('end'))
const settle = (d: Doc) => docxWritten({ editor: d.ed, st: d.st })
const textOf = (b: Block) => (b.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('') : '')
const cellText = (c: TableCell) => c.blocks.map(textOf).join('')
const tableOf = (d: Doc) => d.st.blocks.find((b): b is Table => b.t === 'tbl')!
/** every cell where the grid has it: `row,column text`, with `columns x rows` when it is merged */
const grid = (t: Table) => gridOf(t).cells.map(({ ri, g, cell }) => `${ri},${g} ${cellText(cell)}${cell.colSpan > 1 || cell.rowSpan > 1 ? ` ${cell.colSpan}x${cell.rowSpan}` : ''}`)
/** the grid positions no cell covers */
const holes = (t: Table) => {
  const { nCols, at } = gridOf(t)
  return t.rows.flatMap((_, ri) => Array.from({ length: nCols }, (_, g) => (at(ri, g) ? '' : `${ri},${g}`)).filter(Boolean))
}
const xmlOf = async (saved: Blob) => (await ZipArchive.open(new BlobSource(saved))).text('word/document.xml')

/** the table as it is in the saved file (saved twice: the same both times) */
async function reopened(d: Doc) {
  const saved = await d.client.call('save')
  expect(await xmlOf(await d.client.call('save'))).toBe(await xmlOf(saved))
  return tableOf(await open(saved))
}

/** the selection from the cell at grid position `a` to the one at `b` */
function select(d: Doc, a: [number, number], b = a) {
  const bi = d.st.blocks.indexOf(tableOf(d))
  const pa = ([ri, g]: [number, number]) => {
    const c = gridOf(tableOf(d)).at(ri, g)!
    return `${bi}.${c.ri}.${c.ci}.0`
  }
  const sel: Sel = { a: { pa: pa(a), o: 0 }, f: { pa: pa(b), o: 0 } }
  d.ed.input.lastSel = sel
  return sel
}
function merge(d: Doc, a: [number, number], b: [number, number]) {
  select(d, a, b)
  expect(d.ed.mergeCells()).toBe(true)
}
function op(d: Doc, at: [number, number], kind: Parameters<Doc['ed']['tableOp']>[0]) {
  select(d, at)
  d.ed.tableOp(kind)
}

const letters = (rows: number, cols: number) => Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => String.fromCharCode(97 + r * cols + c)))

describe('a column inserted beside merged rows (#130)', () => {
  // [the table's size, the merges, the cell of the caret, where the column goes, the grid after it]
  type At = [number, number]
  const cases: [string, [number, number], [At, At][], At, 'colLeft' | 'colRight', string[]][] = [
    ['whole rows at the top, left edge', [3, 2], [[[0, 0], [1, 1]]], [2, 0], 'colLeft', ['0,0 ', '0,1 abcd 2x2', '1,0 ', '2,0 ', '2,1 e', '2,2 f']],
    ['whole rows at the top, right edge', [3, 2], [[[0, 0], [1, 1]]], [2, 1], 'colRight', ['0,0 abcd 2x2', '0,2 ', '1,2 ', '2,0 e', '2,1 f', '2,2 ']],
    ['whole rows in the middle, left edge', [4, 2], [[[1, 0], [2, 1]]], [0, 0], 'colLeft', ['0,0 ', '0,1 a', '0,2 b', '1,0 ', '1,1 cdef 2x2', '2,0 ', '3,0 ', '3,1 g', '3,2 h']],
    ['whole rows at the bottom, left edge', [3, 2], [[[1, 0], [2, 1]]], [0, 0], 'colLeft', ['0,0 ', '0,1 a', '0,2 b', '1,0 ', '1,1 cdef 2x2', '2,0 ']],
    ['whole rows at the bottom, right edge', [3, 2], [[[1, 0], [2, 1]]], [0, 1], 'colRight', ['0,0 a', '0,1 b', '0,2 ', '1,0 cdef 2x2', '1,2 ', '2,2 ']],
    ['three whole rows, left edge', [4, 2], [[[0, 0], [2, 1]]], [3, 0], 'colLeft', ['0,0 ', '0,1 abcdef 2x3', '1,0 ', '2,0 ', '3,0 ', '3,1 g', '3,2 h']],
    ['between two merged blocks', [3, 2], [[[0, 0], [1, 0]], [[0, 1], [1, 1]]], [2, 0], 'colRight', ['0,0 ac 1x2', '0,1 ', '0,2 bd 1x2', '1,1 ', '2,0 e', '2,1 ', '2,2 f']],
    ['left of two merged blocks', [3, 2], [[[0, 0], [1, 0]], [[0, 1], [1, 1]]], [2, 0], 'colLeft', ['0,0 ', '0,1 ac 1x2', '0,2 bd 1x2', '1,0 ', '2,0 ', '2,1 e', '2,2 f']],
    ['through the merged rows', [3, 2], [[[0, 0], [1, 1]]], [2, 0], 'colRight', ['0,0 abcd 3x2', '2,0 e', '2,1 ', '2,2 f']],
  ]
  for (const [name, [rows, cols], merges, at, kind, want] of cases) test(name, async () => {
    const d = await open(await file(table(letters(rows, cols))))
    for (const [a, b] of merges) merge(d, a, b)
    const before = grid(tableOf(d))
    op(d, at, kind)
    await settle(d)
    expect(grid(tableOf(d))).toEqual(want)
    expect(holes(tableOf(d))).toEqual([])
    expect(grid(await reopened(d))).toEqual(want)

    d.ed.undo()
    await settle(d)
    expect(grid(tableOf(d))).toEqual(before)
    expect(grid(await reopened(d))).toEqual(before)
    d.ed.redo()
    await settle(d)
    expect(grid(tableOf(d))).toEqual(want)
    expect(grid(await reopened(d))).toEqual(want)
  })

  test('the new cells take what is typed in them, and have the merged cell’s fill', async () => {
    const d = await open(await file(table(letters(3, 2))))
    merge(d, [0, 0], [1, 1])
    select(d, [0, 0])
    d.ed.setCellShade('#ffcc00')
    op(d, [2, 0], 'colLeft')
    opInsert(d.ed, select(d, [1, 0]), 'typed')
    await settle(d)
    const t = await reopened(d)
    expect(grid(t)).toEqual(['0,0 ', '0,1 abcd 2x2', '1,0 typed', '2,0 ', '2,1 e', '2,2 f'])
    expect(gridOf(t).at(1, 0)!.cell.shd).toBe('#ffcc00')
  })

  test('a collaborator’s copy has the same table, and writes the same file', async () => {
    const src = await file(table(letters(3, 2)))
    const hub = new CollabHub()
    const join = async (name: string) => {
      const d = await open(src)
      return { ...d, collab: startCollab(d.client, { transport: new MemoryTransport(hub, () => 1), room: 'd', user: { name } }) }
    }
    const a = await join('Ann')
    const b = await join('Bob')
    const all = async (cs: Collab[]) => {
      for (let i = 0; i < 300; i++) {
        await Bun.sleep(5)
        await Promise.all(cs.map((c) => c.session.idle()))
        if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    await all([a.collab, b.collab])
    merge(a, [0, 0], [1, 1])
    await all([a.collab, b.collab])
    // (typed in the row below while the column is on its way)
    op(a, [2, 0], 'colLeft')
    opInsert(b.ed, select(b, [2, 0]), 'x')
    await all([a.collab, b.collab])
    await settle(a)
    await settle(b)
    expect(holes(tableOf(b))).toEqual([])
    expect(grid(tableOf(b))).toEqual(grid(tableOf(a)))
    expect(grid(await reopened(b))).toEqual(grid(tableOf(a)))
    expect(await b.client.call('collab.digest')).toBe(await a.client.call('collab.digest'))
    for (const x of [a, b]) x.collab.close()
  })
})

describe('a table with a hole in its grid is saved with every text (#130)', () => {
  const cell = (text: string, tcPr = '') => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${tcPr}</w:tcPr>${para(text)}</w:tc>`
  const down = '<w:vMerge w:val="restart"/>'
  const on = '<w:vMerge/>'
  const tbl = (cols: number, ...rows: string[]) => `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(cols)}</w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join('')}</w:tbl>`
  /** the table written again as it is */
  const rewrite = async (d: Doc) => {
    d.ed.replaceBlocks(d.st.blocks.indexOf(tableOf(d)), 1, [{ ...tableOf(d), tid: 9_000_001 }], null)
    await settle(d)
  }

  // what `insertCol` made of whole merged rows: a collaborator with an older client, or an undo, brings such a table
  for (const [name, cut, want] of [
    ['left of the merged cell', [[1, 0]], ['0,0 a', '0,1 b 2x3', '1,0 ', '2,0 g', '3,0 j', '3,1 k', '3,2 l']],
    ['in two rows', [[1, 0], [2, 0]], ['0,0 a', '0,1 b 2x3', '1,0 ', '2,0 ', '3,0 j', '3,1 k', '3,2 l']],
  ] as [string, [number, number][], string[]][]) test(`a hole ${name}`, async () => {
    const d = await open(await file(table(letters(4, 3))))
    const t = tableOf(d)
    const rows = t.rows.map((r, ri) => ({
      ...r,
      cells: r.cells.flatMap((c, ci) => (ri === 0 && ci === 1 ? [{ ...c, colSpan: 2, rowSpan: 3 }] : (ri < 3 && ci > 0) || cut.some(([r, c]) => r === ri && c === ci) ? [] : [c])),
    }))
    const bi = d.st.blocks.indexOf(t)
    d.ed.replaceBlocks(bi, 1, [{ ...t, rows, tid: 9_000_001 }], null)
    await settle(d)
    expect(holes(tableOf(d))).toEqual(cut.map((p) => p.join()))
    const again = await reopened(d)
    expect(grid(again)).toEqual(want)
    expect(holes(again)).toEqual([])
  })

  test('a row that starts after the first column (gridBefore), beside a merged cell', async () => {
    const d = await open(await file(tbl(2, cell('a') + cell('b', down), `<w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="3000" w:type="dxa"/></w:trPr>${cell('', on)}`, cell('c') + cell('d'))))
    expect(holes(tableOf(d))).toEqual(['1,0'])
    await rewrite(d)
    // (the column is left out in the file again)
    expect(grid(await reopened(d))).toEqual(['0,0 a', '0,1 b 1x2', '2,0 c', '2,1 d'])
  })

  test('the cells of such a row stay in their columns, before and after the merged cell', async () => {
    const before = '<w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="3000" w:type="dxa"/></w:trPr>'
    const at = (xml: string) => {
      const row = xml.split('<w:tr>')[2]
      return [/<w:gridBefore w:val="1"\/>/.test(row), ...row.split('<w:tc>').slice(1).map((c) => (c.includes('<w:vMerge/>') ? 'on' : (/<w:t(?: [^>]*)?>([^<]*)/.exec(c)?.[1] ?? '')))]
    }
    for (const [src, row] of [
      [tbl(3, cell('a') + cell('b') + cell('c', down), `${before}${cell('d')}${cell('', on)}`), ['d', 'on']],
      [tbl(3, cell('a') + cell('b', down) + cell('c'), `${before}${cell('', on)}${cell('d')}`), ['on', 'd']],
    ] as const) {
      const d = await open(await file(src))
      await rewrite(d)
      expect(at(await xmlOf(await d.client.call('save')))).toEqual([true, ...row])
      expect(grid(await reopened(d))).toEqual(grid(tableOf(d)))
    }
    // a cell merged down over the column the row leaves out: the row has it now
    const d = await open(await file(tbl(3, cell('a') + cell('b') + cell('c', down), `${before}${cell('d')}${cell('', on)}`)))
    merge(d, [0, 0], [1, 1])
    await settle(d)
    expect(at(await xmlOf(await d.client.call('save')))).toEqual([false, 'on', 'on'])
    expect(grid(await reopened(d))).toEqual(['0,0 abd 2x2', '0,2 c 1x2'])
  })

  test('a file whose grid has fewer columns than its rows have cells', async () => {
    for (const cols of [0, 1]) {
      const d = await open(await file(tbl(cols, cell('a') + cell('b', down) + cell('c'), cell('d') + cell('', on) + cell('e'))))
      await rewrite(d)
      expect(grid(await reopened(d))).toEqual(['0,0 a', '0,1 b 1x2', '0,2 c', '1,0 d', '1,2 e'])
    }
  })

  test('a hole of any width is one cell', async () => {
    const wide = 1_000_000_000
    const d = await open(await file(tbl(2, cell('a', `<w:gridSpan w:val="${wide}"/>`) + cell('b', down), cell('', `<w:gridSpan w:val="${wide}"/>`) + cell('', on))))
    const t = tableOf(d)
    // (as the editor may have it: the second row without a cell of its own, the merged one over both)
    const rows = [{ ...t.rows[0], cells: [t.rows[0].cells[0], { ...t.rows[0].cells[1], rowSpan: 2 }] }, { ...t.rows[1], cells: [] }]
    d.ed.replaceBlocks(d.st.blocks.indexOf(t), 1, [{ ...t, rows, tid: 9_000_001 }], null)
    await settle(d)
    const xml = await xmlOf(await d.client.call('save'))
    expect(xml.match(/<w:tc>/g)).toHaveLength(4)
    expect(xml.match(new RegExp(`w:gridSpan w:val="${wide}"`, 'g'))).toHaveLength(2)
  })

  test('spans no number is exact for: the table is written, with every text', async () => {
    const huge = '<w:gridSpan w:val="10000000000000000"/>'
    const d = await open(await file(tbl(2, cell('a', huge) + cell('b', down), cell('c', huge) + cell('', on))))
    await rewrite(d)
    const xml = await xmlOf(await d.client.call('save'))
    expect(xml.match(/<w:tc>/g)).toHaveLength(4)
    for (const t of 'abc') expect(xml).toContain(`>${t}<`)
  })

  test('a row shorter than the others stays so', async () => {
    const d = await open(await file(tbl(3, cell('a') + cell('b') + cell('c'), cell('d'), cell('e') + cell('f') + cell('g'))))
    await rewrite(d)
    expect(grid(await reopened(d))).toEqual(['0,0 a', '0,1 b', '0,2 c', '1,0 d', '2,0 e', '2,1 f', '2,2 g'])
  })
})

describe('random merges, rows and columns (#130)', () => {
  const FROM = Number(process.env.FUZZ_FROM ?? 1)
  const SEEDS = Number(process.env.FUZZ_SEEDS ?? 15)
  test(`${SEEDS} tables are saved as the editor has them`, async () => {
    for (let seed = FROM; seed < FROM + SEEDS; seed++) {
      let s = seed * 2654435761
      // (mulberry32)
      const int = (n: number) => {
        s = (s + 0x6d2b79f5) | 0
        let x = Math.imul(s ^ (s >>> 15), 1 | s)
        x = (x + Math.imul(x ^ (x >>> 7), 61 | x)) ^ x
        return ((x ^ (x >>> 14)) >>> 0) % n
      }
      const d = await open(await file(table(letters(2 + int(3), 1 + int(4)))))
      const log: string[] = []
      let typed = 0
      for (let step = 0; step < 8; step++) {
        const t = tableOf(d)
        const at = (): [number, number] => [int(t.rows.length), int(gridOf(t).nCols)]
        const a = at()
        const what = (['merge', 'merge', 'merge', 'colLeft', 'colRight', 'colLeft', 'colRight', 'rowAbove', 'rowBelow', 'delRow', 'delCol', 'unmerge', 'undo', 'redo'] as const)[int(14)]
        if (what === 'merge') {
          const b = at()
          log.push(`merge ${a} ${b}`)
          select(d, a, b)
          d.ed.mergeCells()
        } else if (what === 'unmerge') {
          select(d, a)
          if (d.ed.unmergeCell()) log.push(`unmerge ${a}`)
        } else if (what === 'undo') d.ed.undo(), log.push(what)
        else if (what === 'redo') d.ed.redo(), log.push(what)
        else {
          // (the last row or column taken out: no table left; a row left with no cell of its own: #133)
          if (what === 'delRow' && t.rows.length < 2) continue
          if (what === 'delCol' && (gridOf(t).nCols < 2 || t.rows.some((r, ri) => r.cells.every((c) => c.colSpan === 1 && c === gridOf(t).at(ri, a[1])?.cell)))) continue
          log.push(`${what} ${a}`)
          op(d, a, what)
        }
        // every new cell gets a text of its own
        const now = tableOf(d)
        for (const c of gridOf(now).cells) if (!cellText(c.cell)) opInsert(d.ed, select(d, [c.ri, c.g]), `<${++typed}>`)
        await settle(d)
        const said = `seed ${seed}: ${log.join('; ')}`
        expect({ said, holes: holes(tableOf(d)) }).toEqual({ said, holes: [] })
        const again = tableOf(await open(await d.client.call('save')))
        expect({ said, grid: grid(again) }).toEqual({ said, grid: grid(tableOf(d)) })
      }
    }
  }, 600_000)
})

describe('a row that starts after the first column keeps its cells in their columns (#213)', () => {
  const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`
  const left = (n: number) => `<w:trPr><w:gridBefore w:val="${n}"/><w:wBefore w:w="${n * 3000}" w:type="dxa"/></w:trPr>`
  const tbl = (...rows: string[]) => `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(3)}</w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join('')}</w:tbl>`
  /** a b c / _ e f / _ _ i */
  const steps = () => file(tbl(cell('a') + cell('b') + cell('c'), left(1) + cell('e') + cell('f'), left(2) + cell('i')))
  const START = ['0,0 a', '0,1 b', '0,2 c', '1,1 e', '1,2 f', '2,2 i']
  const before = async (d: Doc) => [...(await xmlOf(await d.client.call('save'))).matchAll(/<w:tr>(?:<w:trPr>(.*?)<\/w:trPr>)?/g)].map((m) => Number(/gridBefore w:val="(\d+)"/.exec(m[1] ?? '')?.[1] ?? 0))

  test('read: the grid, and the empty places of each row', async () => {
    const d = await open(await steps())
    expect(grid(tableOf(d))).toEqual(START)
    expect(gapsOf(tableOf(d))).toEqual([[], [[0, 1]], [[0, 2]]])
  })

  // [the cell of the caret, the command, the grid after it, the columns each row leaves out in the file]
  for (const [name, at, kind, want, out] of [
    ['a column left of the first', [0, 0], 'colLeft', ['0,0 ', '0,1 a', '0,2 b', '0,3 c', '1,2 e', '1,3 f', '2,3 i'], [0, 2, 3]],
    ['a column right of the first', [0, 0], 'colRight', ['0,0 a', '0,1 ', '0,2 b', '0,3 c', '1,2 e', '1,3 f', '2,3 i'], [0, 2, 3]],
    ['a column left of the first cell of a row', [1, 1], 'colLeft', ['0,0 a', '0,1 ', '0,2 b', '0,3 c', '1,1 ', '1,2 e', '1,3 f', '2,3 i'], [0, 1, 3]],
    ['the first column deleted', [0, 0], 'delCol', ['0,0 b', '0,1 c', '1,0 e', '1,1 f', '2,1 i'], [0, 0, 1]],
    ['a row below', [1, 1], 'rowBelow', ['0,0 a', '0,1 b', '0,2 c', '1,1 e', '1,2 f', '2,1 ', '2,2 ', '3,2 i'], [0, 1, 1, 2]],
    ['the first row deleted', [0, 0], 'delRow', ['0,1 e', '0,2 f', '1,2 i'], [1, 2]],
  ] as [string, [number, number], Parameters<Doc['ed']['tableOp']>[0], string[], number[]][]) test(name, async () => {
    const d = await open(await steps())
    op(d, at, kind)
    await settle(d)
    expect(grid(tableOf(d))).toEqual(want)
    expect(await before(d)).toEqual(out)
    expect(grid(await reopened(d))).toEqual(want)
    d.ed.undo()
    await settle(d)
    expect(grid(tableOf(d))).toEqual(START)
    expect(await before(d)).toEqual([0, 1, 2])
  })

  test('a cell merged down over one of the columns left out: the other one is an empty cell', async () => {
    const d = await open(await file(tbl(cell('a') + cell('b') + cell('c'), left(2) + cell('f'), cell('g') + cell('h') + cell('i'))))
    merge(d, [0, 0], [2, 0])
    await settle(d)
    expect(grid(tableOf(d))).toEqual(['0,0 ag 1x3', '0,1 b', '0,2 c', '1,2 f', '2,1 h', '2,2 i'])
    expect(gapsOf(tableOf(d))).toEqual([[], [[1, 1]], []])
    expect(grid(await reopened(d))).toEqual(['0,0 ag 1x3', '0,1 b', '0,2 c', '1,1 ', '1,2 f', '2,1 h', '2,2 i'])
    // split again, or its first row deleted: the cells of the row stay where they are
    for (const kind of ['split', 'delRow'] as const) {
      const x = await open(await file(tbl(cell('a') + cell('b') + cell('c'), left(2) + cell('f'), cell('g') + cell('h') + cell('i'))))
      merge(x, [0, 0], [2, 0])
      select(x, [0, 0])
      if (kind === 'split') x.ed.unmergeCell()
      else x.ed.tableOp('delRow')
      await settle(x)
      const want = kind === 'split' ? ['0,0 ag', '0,1 b', '0,2 c', '1,0 ', '1,1 ', '1,2 f', '2,0 ', '2,1 h', '2,2 i'] : ['0,0 ag 1x2', '0,1 ', '0,2 f', '1,1 h', '1,2 i']
      expect(grid(tableOf(x))).toEqual(want)
      expect(grid(await reopened(x))).toEqual(want)
    }
  })

  test('a row put in beside a merged cell that covers the columns left out starts at the first one', async () => {
    const d = await open(await file(tbl(cell('a') + cell('b') + cell('c'), left(1) + cell('e') + cell('f'))))
    merge(d, [0, 0], [1, 1])
    op(d, [1, 2], 'rowBelow')
    await settle(d)
    const want = ['0,0 abe 2x2', '0,2 c', '1,2 f', '2,0  2x1', '2,2 ']
    expect(grid(tableOf(d))).toEqual(want)
    expect(grid(await reopened(d))).toEqual(want)
  })

  test('the empty cell made beside a merged one can be typed in', async () => {
    const d = await open(await file(tbl(cell('a') + cell('b') + cell('c'), left(2) + cell('f'), cell('g') + cell('h') + cell('i'))))
    merge(d, [0, 0], [2, 0])
    op(d, [0, 0], 'delRow')
    await settle(d)
    expect(tableOf(d).rows[0].cells.map((c) => c.blocks.length)).toEqual([2, 1, 1])
  })

  test('two merged cells over the columns left out: each place left is one of its own', () => {
    const c = (text: string, colSpan = 1, rowSpan = 1): TableCell => ({ blocks: [{ t: 'p', runs: [{ t: 'text', text, s: {} }], ps: {} } as Paragraph], colSpan, rowSpan, borders: {}, pad: [0, 0, 0, 0] })
    const mk = () => ({ t: 'p', runs: [], ps: {} }) as unknown as Paragraph
    const t: Table = { t: 'tbl', cols: [10, 10, 10, 10], rows: [{ cells: [c('a', 1, 3), c('b', 1, 3), c('c'), c('d')] }, { before: 3, cells: [c('e')] }, { cells: [c('g'), c('h')] }] }
    expect(gapsOf(t)).toEqual([[], [[2, 1]], []])
    expect(gapsOf({ ...t, rows: [{ cells: [c('a'), c('b', 1, 2), c('c'), c('d')] }, t.rows[1]] })).toEqual([[], [[0, 1], [2, 1]]])
    // split: the other merged cell keeps its column, and one empty cell is left
    const split = unmergeCell(t, 0, 0, mk)!
    expect(gridOf(split).cells.filter((x) => x.ri === 1).map((x) => [x.g, x.cell.colSpan])).toEqual([[0, 1], [2, 1], [3, 1]])
    expect(gridOf(split).nCols).toBe(4)
  })

  test('columns resized: the width left out is that of the columns', async () => {
    const d = await open(await steps())
    const bi = d.st.blocks.indexOf(tableOf(d))
    d.ed.setColumnWidths(bi, [75, 225, 150])
    await settle(d)
    const xml = await xmlOf(await d.client.call('save'))
    expect([...xml.matchAll(/<w:wBefore w:w="(\d+)"/g)].map((m) => m[1])).toEqual(['1500', '6000'])
  })

  // (the row the new one was made like is written before it, without its w:gridBefore by then)
  test('a new row, and a merge that covers the columns left out, in one save', async () => {
    const d = await open(await file(tbl(cell('a') + cell('b') + cell('c'), left(2) + cell('f'))))
    op(d, [1, 2], 'rowBelow')
    merge(d, [0, 1], [1, 2])
    await settle(d)
    const want = ['0,0 a', '0,1 bcf 2x2', '2,2 ']
    expect(grid(tableOf(d))).toEqual(want)
    expect(await before(d)).toEqual([0, 0, 2])
    // (the first column of the second row, left out beside the merged cell, is an empty cell in the file)
    expect(grid(await reopened(d))).toEqual([...want.slice(0, 2), '1,0 ', '2,2 '])

    // the other order
    const four = `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(4)}</w:tblGrid><w:tr>${'abcd'.split('').map(cell).join('')}</w:tr><w:tr>${left(2)}${cell('f')}${cell('g')}</w:tr></w:tbl>`
    const x = await open(await file(four))
    merge(x, [0, 1], [1, 2])
    op(x, [1, 3], 'rowBelow')
    await settle(x)
    expect(grid(tableOf(x))).toEqual(['0,0 a', '0,1 bcf 2x2', '0,3 d', '1,3 g', '2,1  2x1', '2,3 '])
    expect(await before(x)).toEqual([0, 0, 1])
    expect(grid(await reopened(x))).toEqual(['0,0 a', '0,1 bcf 2x2', '0,3 d', '1,0 ', '1,3 g', '2,1  2x1', '2,3 '])
  })

  test('a new row with no cell of its own (a merged one goes on in it) leaves the same columns out', async () => {
    const d = await open(await file(tbl(left(2) + cell('c'), left(2) + cell('f'), cell('g') + cell('h') + cell('i'))))
    merge(d, [0, 2], [1, 2])
    op(d, [0, 2], 'rowBelow')
    op(d, [0, 2], 'colRight')
    await settle(d)
    const want = ['0,2 cf 1x3', '0,3 ', '1,3 ', '2,3 ', '3,0 g', '3,1 h', '3,2 i', '3,3 ']
    expect(grid(tableOf(d))).toEqual(want)
    expect(grid(await reopened(d))).toEqual(want)
  })

  test('random commands in one save: the file has the table of the editor', async () => {
    const FROM = Number(process.env.FUZZ_FROM ?? 1)
    for (let seed = FROM; seed < FROM + Number(process.env.FUZZ_SEEDS ?? 60); seed++) {
      let s = seed * 2654435761
      const int = (n: number) => {
        s = (s + 0x6d2b79f5) | 0
        let x = Math.imul(s ^ (s >>> 15), 1 | s)
        x = (x + Math.imul(x ^ (x >>> 7), 61 | x)) ^ x
        return ((x ^ (x >>> 14)) >>> 0) % n
      }
      let n = 0
      const cols = 2 + int(4)
      const rows = Array.from({ length: 2 + int(3) }, () => {
        const from = int(3) ? int(cols) : 0
        return `<w:tr>${from ? left(from) : ''}${Array.from({ length: cols - from }, () => cell(String.fromCharCode(97 + n++))).join('')}</w:tr>`
      })
      const d = await open(await file(`<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(cols)}</w:tblGrid>${rows.join('')}</w:tbl>`))
      const log: string[] = []
      for (let step = 1 + int(6); step > 0; step--) {
        const { cells, nCols } = gridOf(tableOf(d))
        const at = () => {
          const c = cells[int(cells.length)]
          return [c.ri, c.g] as [number, number]
        }
        const a = at()
        const what = (['merge', 'merge', 'merge', 'unmerge', 'undo', 'redo', 'colLeft', 'colRight', 'rowAbove', 'rowBelow', 'rowAbove', 'rowBelow', 'delRow', 'delCol'] as const)[int(14)]
        if ((what === 'delRow' && tableOf(d).rows.length < 2) || (what === 'delCol' && nCols < 2)) continue
        const b = what === 'merge' ? at() : a
        log.push(`${what} ${a} ${b}`)
        select(d, a, b)
        if (what === 'merge') d.ed.mergeCells()
        else if (what === 'unmerge') d.ed.unmergeCell()
        else if (what === 'undo' || what === 'redo') d.ed[what]()
        else d.ed.tableOp(what)
        if (!d.st.blocks.some((x) => x.t === 'tbl')) break
        for (const c of gridOf(tableOf(d)).cells) if (!cellText(c.cell)) opInsert(d.ed, select(d, [c.ri, c.g]), `<${++n}>`)
      }
      if (!d.st.blocks.some((x) => x.t === 'tbl')) continue
      await settle(d)
      const now = tableOf(d)
      const gaps = gapsOf(now)
      const again = tableOf(await open(await d.client.call('save')))
      // (an empty cell of the file may stand in a place left out: a merged cell covers the rest of it)
      const filler = ({ ri, g, cell }: ReturnType<typeof gridOf>['cells'][number]) => !cellText(cell) && gaps[ri].some(([from, k]) => from <= g && g < from + k)
      const said = `seed ${seed}: ${log.join('; ')}`
      expect({ said, grid: grid(again).filter((_, i) => !filler(gridOf(again).cells[i])) }).toEqual({ said, grid: grid(now) })
      for (const client of clients.splice(0)) client.destroy()
    }
  }, 600_000)

  test('a damaged number of columns: whole, or none', async () => {
    for (const [v, at] of [['2.7', 2], ['0.5', 0], ['-1', 0], ['x', 0], ['3', 0], ['1000000000', 0]] as const) {
      const d = await open(await file(tbl(cell('a') + cell('b') + cell('c'), `<w:trPr><w:gridBefore w:val="${v}"/></w:trPr>${cell('f')}`)))
      expect([v, grid(tableOf(d))[3]]).toEqual([v, `1,${at} f`])
      // (written with one column more, it still says what is on screen)
      op(d, [0, 2], 'colRight')
      await settle(d)
      expect([v, grid(await reopened(d))]).toEqual([v, grid(tableOf(d))])
    }
  })

  test('the empty places of thousands of rows are found in one pass', () => {
    const c = (): TableCell => ({ blocks: [], colSpan: 1, rowSpan: 1, borders: {}, pad: [0, 0, 0, 0] })
    const t: Table = { t: 'tbl', cols: [10, 10, 10], rows: Array.from({ length: 20_000 }, () => ({ before: 1, cells: [c(), c()] })) }
    const from = performance.now()
    expect(gapsOf(t)[19_999]).toEqual([[0, 1]])
    // (a few ms; 8 s when each row looks through the cells of all)
    expect(performance.now() - from).toBeLessThan(1000)
  })

  test('as text and as a web page: under their columns', async () => {
    const { st } = await open(await steps())
    expect(docxToText(st.blocks)).toContain('a\tb\tc\n\te\tf\n\t\ti\n')
    expect(docxBodyHtml(st.blocks)).toMatch(/<tr><td><\/td><td[^>]*>e<\/td>[\s\S]*<tr><td colspan="2"><\/td><td[^>]*>i<\/td>/)
  })
})

describe('a row that ends before the last column adds up to the grid (#744)', () => {
  const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`
  const short = (n: number) => `<w:trPr><w:gridAfter w:val="${n}"/><w:wAfter w:w="${n * 2000}" w:type="dxa"/></w:trPr>`
  const tbl = (cols: number, ...rows: string[]) => `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(cols)}</w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join('')}</w:tbl>`
  /** A1 B1 C1 / A2 B2 C2 / A3 B3 _ */
  const steps = () => file(tbl(3, cell('A1') + cell('B1') + cell('C1'), cell('A2') + cell('B2') + cell('C2'), short(1) + cell('A3') + cell('B3')))
  /** of each row in the file: its cells and the columns it says it leaves out, `cells+left out` */
  const rows = async (d: Doc) => {
    const xml = await xmlOf(await d.client.call('save'))
    return [...xml.matchAll(/<w:tr>.*?<\/w:tr>/g)].map(([tr]) => `${tr.match(/<w:tc>/g)!.length}+${/gridAfter w:val="(\d+)"/.exec(tr)?.[1] ?? 0}`)
  }
  const widths = async (d: Doc) => [...(await xmlOf(await d.client.call('save'))).matchAll(/<w:wAfter w:w="(\d+)"/g)].map((m) => Number(m[1]))

  // [the cell of the caret, the command, the rows of the file, the widths they leave out]
  for (const [name, at, kind, want, wide] of [
    ['the last column deleted', [0, 2], 'delCol', ['2+0', '2+0', '2+0'], []],
    ['the first column deleted', [0, 0], 'delCol', ['2+0', '2+0', '1+1'], [3000]],
    ['a column left of the last', [0, 2], 'colLeft', ['4+0', '4+0', '3+1'], [1500]],
    ['a column right of the last', [0, 2], 'colRight', ['4+0', '4+0', '3+1'], [1500]],
    ['a row below the short one', [2, 0], 'rowBelow', ['3+0', '3+0', '2+1', '2+1'], [2000, 2000]],
  ] as [string, [number, number], Parameters<Doc['ed']['tableOp']>[0], string[], number[]][]) test(name, async () => {
    const d = await open(await steps())
    op(d, at, kind)
    await settle(d)
    expect(await rows(d)).toEqual(want)
    expect(await widths(d)).toEqual(wide)
    d.ed.undo()
    await settle(d)
    expect(await rows(d)).toEqual(['3+0', '3+0', '2+1'])
    expect(await widths(d)).toEqual([2000])
  })

  test('two columns left out, one of them deleted', async () => {
    const d = await open(await file(tbl(3, cell('a') + cell('b') + cell('c'), short(2) + cell('d'))))
    op(d, [0, 2], 'delCol')
    await settle(d)
    expect(await rows(d)).toEqual(['2+0', '1+1'])
    expect(grid(await reopened(d))).toEqual(['0,0 a', '0,1 b', '1,0 d'])
  })
})

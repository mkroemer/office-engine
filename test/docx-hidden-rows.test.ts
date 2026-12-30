/** Commands beside and over the hidden rows of a table: nothing is put, taken or lost where it is not seen (#325) */
import { afterEach, describe, expect, test } from 'bun:test'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { isHidden } from '../src/core/docx/table-look'
import type { Table } from '../src/core/docx/types'
import { gridOf } from '../src/react/docx/tables'
import { bareDocx, para } from './docx-builder'
import { caret, load, tableAt, textOf } from './docx-table-harness'

type Doc = Awaited<ReturnType<typeof load>>
const docs: Doc[] = []
const rooms: { close(): void }[] = []
afterEach(() => {
  for (const r of rooms.splice(0)) r.close()
  for (const d of docs.splice(0)) d.close()
})

const line = (s: string, color = 'FF0000') => `<w:${s} w:val="single" w:sz="8" w:space="0" w:color="${color}"/>`
/**
 * A table of rows as 'a b' (a cell each); '#' before a row: it is hidden. 'v:x' begins a merged cell, '^' goes on in it,
 * '/' in a cell's text is a new paragraph, 'x!' a cell with lines across it.
 */
const table = (...rows: string[]) =>
  `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="1500"/>'.repeat(rows[0].replace('#', '').split(' ').length)}</w:tblGrid>${rows
    .map((r) => {
      const cells = r.replace('#', '').split(' ').map((c) => {
        const pr = `<w:tcW w:w="1500" w:type="dxa"/>${c.startsWith('v:') ? '<w:vMerge w:val="restart"/>' : c === '^' ? '<w:vMerge/>' : ''}${c.endsWith('!') ? `<w:tcBorders>${line('left', '0000FF')}${line('tl2br')}${line('tr2bl')}</w:tcBorders>` : ''}`
        return `<w:tc><w:tcPr>${pr}</w:tcPr>${c.replace(/^v:|^\^$|!$/g, '').split('/').map((x) => para(x)).join('')}</w:tc>`
      })
      return `<w:tr>${r[0] === '#' ? '<w:trPr><w:hidden/></w:trPr>' : ''}${cells.join('')}</w:tr>`
    })
    .join('')}</w:tbl>`
const open = async (body: string) => {
  const d = await load(await bareDocx(body))
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  docs.push(d)
  return d
}
/** the rows as `table` takes them: what each cell holds, '#' before a row that is not on the page */
const rowsOf = (t: Table) => t.rows.map((r) => (isHidden(r) ? '#' : '') + r.cells.map((c) => c.blocks.map(textOf).join('/')).join(' '))
const both = async (d: Doc, i = 0) => {
  const again = await d.reopen()
  docs.push(again)
  const now = rowsOf(tableAt(d.blocks, i))
  expect(rowsOf(tableAt(again.blocks, i))).toEqual(now)
  return now
}
/** where the caret is once a command is done */
const at = (d: Doc) => (d.ed as unknown as { pendingSel?: { f: { pa: string; o: number } } | null }).pendingSel?.f
const pick = (d: Doc, a: string, f = a) => {
  const p = d.ed.para(f)!
  d.ed.input.lastSel = { a: { pa: a, o: 0 }, f: { pa: f, o: a === f ? 0 : textOf(p).length } }
  return d.ed.input.lastSel
}
const run = (d: Doc, pa: string, kind: Parameters<Doc['ed']['tableOp']>[0]) => {
  pick(d, pa)
  d.ed.tableOp(kind)
  return at(d)?.pa
}
const paste = async (d: Doc, pa: string, ...rows: string[]) => {
  const html = `<table>${rows.map((r) => `<tr>${r.split(' ').map((c) => `<td>${c}</td>`).join('')}</tr>`).join('')}</table>`
  d.ed.pasteRich(pick(d, pa), { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
  await d.settle()
}
const take = (d: Doc, a: string, f: string, cut = false) => {
  const got: Record<string, string> = {}
  d.ed.copy(pick(d, a, f), { setData: (t: string, v: string) => (got[t] = v) } as unknown as DataTransfer, cut)
  return got['text/plain']
}
const THREE = table('a b', '#h i', 'c d')

describe('the caret goes where text is seen (#325)', () => {
  test('Delete row: to the next row that is shown, else the one before', async () => {
    let d = await open(THREE + para('z'))
    expect(run(d, '0.0.0.0', 'delRow')).toBe('0.1.0.0')
    expect(await both(d)).toEqual(['#h i', 'c d'])
    d = await open(table('a b', '#h i', '#j k') + para('z'))
    d.ed.tab(pick(d, '0.0.1.0'), false)
    expect(at(d)?.pa).toBe('0.1.0.0')
    expect(run(d, '0.1.1.0', 'delRow')).toBe('0.0.0.0')
    expect(await both(d)).toEqual(['a b', '#h i', '#j k'])
  })

  test('Delete row of the only row shown: out of the table; undone, back in the row', async () => {
    const d = await open(para('y') + table('#g g', 'a b', '#h i') + para('z'))
    expect(run(d, '1.1.0.0', 'delRow')).toBe('2')
    expect(await both(d)).toEqual(['#g g', '#h i'])
    d.ed.undo()
    expect(at(d)?.pa).toBe('1.1.0.0')
    expect(await both(d)).toEqual(['#g g', 'a b', '#h i'])
    d.ed.redo()
    expect(at(d)?.pa).toBe('2')
    // (nothing after it takes text: before it)
    const e = await open(para('yes') + table('a b', '#h i'))
    run(e, '1.0.0.0', 'delRow')
    expect(at(e)).toEqual({ pa: '0', o: 3 })
  })

  test('Delete table: into the next table past its hidden first row', async () => {
    const d = await open(para('y') + table('a b') + para('') + table('#h i', 'c d') + para('z'))
    d.ed.replaceBlocks(2, 1, [], caret('1.0.0.0'))
    expect(run(d, '1.0.0.0', 'delTable')).toBe('1.1.0.0')
  })

  test('Delete column, when no cell is left beside it', async () => {
    const d = await open(table('#h i', 'a b') + para('z'))
    expect(run(d, '0.1.0.0', 'delCol')).toBe('0.1.0.0')
    expect(run(d, '0.1.0.0', 'delCol')).toBe('0')
    expect(tableAt(d.blocks)).toBeUndefined()
  })

  test('→ at the end of the last row that is shown leaves the table', async () => {
    const d = await open(table('a b', '#h i', '#j k') + para('z'))
    expect(d.ed.arrow(caret('0.0.1.0', 1), 1)).toBe(true)
    expect(at(d)?.pa).toBe('1')
    expect(d.ed.arrow(caret('0.0.0.0', 1), 1)).toBe(false)
    const e = await open(THREE + para('z'))
    expect(e.ed.arrow(caret('0.0.1.0', 1), 1)).toBe(false)
  })

  test('all of the document begins and ends in what is shown', async () => {
    const d = await open(table('#h i', 'a b', '#j k'))
    expect([d.ed.all()?.a.pa, d.ed.all()?.f.pa, d.ed.textStart()?.pa]).toEqual(['0.1.0.0', '0.1.1.0', '0.1.0.0'])
  })

  test('Backspace and Delete take the empty paragraph before the table, Enter at its start puts one there', async () => {
    let d = await open(para('') + table('#h i', 'a b') + para('z'))
    expect(d.ed.backspaceAtStart('1.1.0.0', d.ed.para('1.1.0.0')!)).toBe(true)
    expect([d.blocks[0].t, at(d)?.pa]).toEqual(['tbl', '0.1.0.0'])
    expect(d.ed.enterAtStart('0.1.0.0')).toBe(true)
    expect([d.blocks[0].t, at(d)?.pa]).toEqual(['p', '0'])
    d = await open(para('') + table('#h i', 'a b') + para('z'))
    expect(d.ed.deleteAtEnd('0')).toBe(true)
    expect(at(d)?.pa).toBe('0.1.0.0')
  })

  test('the next tracked change is one that is shown', async () => {
    const ins = (t: string) => `<w:p><w:ins w:id="${t.length}" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>${t}</w:t></w:r></w:ins></w:p>`
    const d = await open(table('a b', '#h i', 'c d').replace(para('h'), ins('hid')).replace(para('d'), ins('shown')) + para('z'))
    pick(d, '0.0.0.0')
    expect(d.ed.gotoChange(1)).toBe(true)
    expect(d.ed.input.lastSel?.a.pa).toBe('0.2.1.0')
    expect(d.ed.gotoChange(1)).toBe(false)
    // (accepting all of them is of the whole document)
    expect(d.ed.changeCount()).toBe(2)
  })
})

describe('text goes where it is seen, and what is not seen stays (#325)', () => {
  test('cells pasted pass over a hidden row; rows are added after the last one shown', async () => {
    let d = await open(THREE + para('z'))
    await paste(d, '0.0.0.0', '1 2', '3 4', '5 6')
    expect(await both(d)).toEqual(['1 2', '#h i', '3 4', '5 6'])
    expect(at(d)?.pa).toBe('0.3.1.0')
    d.ed.undo()
    expect(await both(d)).toEqual(['a b', '#h i', 'c d'])
    d = await open(table('#g g', 'a b', '#h i', '#j k') + para('z'))
    await paste(d, '0.1.0.0', '1', '2', '3')
    expect(await both(d)).toEqual(['#g g', '1 b', '2 ', '3 ', '#h i', '#j k'])
    // (a merged cell that goes on in a hidden row does not take in what is put below it)
    d = await open(table('v:a b', '#^ i') + para('z'))
    await paste(d, '0.0.0.0', '1 2', '3 4', '5 6')
    expect(await both(d)).toEqual(['1 2', '#i', '3 4', '5 6'])
  })

  test('cells copied and cut are those shown; a cut leaves the hidden ones as they are', async () => {
    const d = await open(table('a b', '#h i', 'c d', '#v:j k', '^ e') + para('z'))
    expect(take(d, '0.0.0.0', '0.2.1.0')).toBe('a\tb\nc\td')
    // (the second column alone: its row is on the page for the merged cell beside it)
    expect(take(d, '0.2.1.0', '0.4.0.0')).toBe('d\nk\ne')
    expect(take(d, '0.0.0.0', '0.2.1.0', true)).toBe('a\tb\nc\td')
    expect((await both(d)).slice(0, 3)).toEqual([' ', '#h i', ' '])
    expect(at(d)?.pa).toBe('0.0.0.0')
  })

  test('Merge cells has the text of the rows shown; hidden rows alone are nothing to merge', async () => {
    const d = await open(THREE + para('z'))
    pick(d, '0.0.0.0', '0.2.0.0')
    expect(d.ed.cellRange()?.cells).toBe(2)
    expect(d.ed.mergeCells()).toBe(true)
    expect(await both(d)).toEqual(['a/c b', '#i', 'd'])
    d.ed.undo()
    expect(await both(d)).toEqual(['a b', '#h i', 'c d'])
    d.ed.redo()
    expect(await both(d)).toEqual(['a/c b', '#i', 'd'])
    // (a cell over hidden rows only is one cell)
    const e = await open(table('v:a b', '#^ i') + para('z'))
    pick(e, '0.0.0.0')
    expect([e.ed.cellRange()?.cells, e.ed.mergeCells()]).toEqual([1, false])
  })

  test('the lower line of cells merged down to a hidden row is that of the last one shown', async () => {
    const d = await open(table('a v:b', '#h ^') + para('z'))
    pick(d, '0.0.0.0')
    d.ed.setCellBorders('bottom', '2pt solid #00ff00')
    pick(d, '0.0.0.0', '0.0.1.0')
    d.ed.mergeCells()
    expect(tableAt(d.blocks).rows[0].cells[0].borders.b).toBe('2pt solid #00ff00')
  })
})

describe('rows (#325)', () => {
  test('a row put in beside a hidden one that is shown for its merged cell is not hidden', async () => {
    for (const [kind, now] of [['rowAbove', [' ', 'm 1', '2']], ['rowBelow', ['m 1', '', '2']]] as const) {
      const d = await open(table('#v:m 1', '^ 2') + para('z'))
      run(d, '0.0.1.0', kind)
      expect(await both(d)).toEqual([...now])
      expect(((await d.xml()).match(/<w:hidden\/>/g) ?? []).length).toBe(1)
    }
  })

  test('a row put in below a cell that goes on in hidden rows only is not part of that cell', async () => {
    const d = await open(table('v:m 1', '#^ 2', 'c d') + para('z'))
    expect(run(d, '0.0.0.0', 'rowBelow')).toBe('0.2.0.0')
    expect(await both(d)).toEqual(['m 1', '#2', ' ', 'c d'])
    expect(tableAt(d.blocks).rows[0].cells[0].rowSpan).toBe(2)
  })

  test('a merged cell whose first row is deleted goes on in the next one shown; hidden ones stay whole', async () => {
    let d = await open(table('v:m 1', '#^ 2', '^ 3') + para('z'))
    expect(run(d, '0.0.1.0', 'delRow')).toBe('0.1.0.0')
    expect(await both(d)).toEqual(['# 2', 'm 3'])
    // (on the page it was a cell of this row alone: it goes with the row)
    d = await open(table('v:m 1', '#^ 2', 'c d') + para('z'))
    expect(run(d, '0.0.0.0', 'delRow')).toBe('0.1.0.0')
    expect(await both(d)).toEqual(['# 2', 'c d'])
  })

  test('a row that is shown stays so when its merged cell is split, cut short or taken out', async () => {
    const body = table('#v:m 1', '^ 2', 'c d') + para('z')
    let d = await open(body)
    pick(d, '0.0.0.0')
    expect(d.ed.unmergeCell()).toBe(true)
    expect(await both(d)).toEqual(['m 1', ' 2', 'c d'])
    expect(await d.xml()).not.toContain('w:hidden')
    d.ed.undo()
    expect(await both(d)).toEqual(['m 1', '2', 'c d'])
    expect(await d.xml()).toContain('<w:hidden/>')
    d = await open(body)
    run(d, '0.1.0.0', 'delRow')
    expect(await both(d)).toEqual(['m 1', 'c d'])
    d = await open(body)
    run(d, '0.0.0.0', 'delCol')
    expect(await both(d)).toEqual(['1', '2', 'd'])
  })
})

describe('lines and fills (#325)', () => {
  const css = '2pt solid #00ff00'

  test('the lines across a cell stay when its other lines are set', async () => {
    for (const preset of ['all', 'none', 'bottom'] as const) {
      const d = await open(table('a!', 'c') + para('z'))
      pick(d, '0.0.0.0')
      d.ed.setCellBorders(preset, css)
      const again = await d.reopen()
      docs.push(again)
      const [now, then] = [d, again].map((x) => tableAt(x.blocks).rows[0].cells[0])
      expect(now.cross).toEqual({ down: '1pt solid #ff0000', up: '1pt solid #ff0000' })
      expect(then.cross).toEqual(now.cross)
      expect(then.borders).toEqual(now.borders)
      expect((await d.xml()).match(/<w:tcBorders>.*?<\/w:tcBorders>/)?.[0].match(/<w:(\w+)/g)?.slice(-2)).toEqual(['<w:tl2br', '<w:tr2bl'])
    }
  })

  test('the outline of a range is drawn by the rows that are shown', async () => {
    const d = await open(table('x y', 'v:a b', '#^ i', 'c d') + para('z'))
    pick(d, '0.1.0.0', '0.1.1.0')
    d.ed.setCellBorders('outer', css)
    const t = tableAt(d.blocks)
    const lines = (ri: number, ci: number) => (['t', 'r', 'b', 'l'] as const).filter((s) => t.rows[ri].cells[ci].borders[s] === css).join('')
    expect([lines(1, 0), lines(1, 1), lines(3, 0), lines(3, 1), lines(0, 1)]).toEqual(['tbl', 'trb', 't', 't', 'b'])
    expect(await d.xml()).toContain('00FF00')
  })

  test('a fill of the range goes to the hidden cells in it too, as in Word', async () => {
    const d = await open(THREE + para('z'))
    pick(d, '0.0.0.0', '0.2.0.0')
    d.ed.setCellShade('#ffff00')
    expect(tableAt(d.blocks).rows.map((r) => r.cells.map((c) => !!c.shd))).toEqual([[true, false], [true, false], [true, false]])
  })
})

test('someone else deletes the row the caret is in: it goes to a row that is shown (#325)', async () => {
  const hub = new CollabHub()
  const src = await bareDocx(THREE + para('z'))
  const copies: (Doc & { collab: ReturnType<typeof startCollab> })[] = []
  for (const name of ['Ann', 'Bob']) {
    const x = await load(src)
    docs.push(x)
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st } as never)
    const collab = startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name } })
    rooms.push(collab)
    copies.push({ ...x, collab })
  }
  const [a, b] = copies
  const quiet = async () => {
    for (let i = 0; i < 3000; i++) {
      await new Promise((r) => setTimeout(r, 1))
      if (i > 20 && copies.every((c) => !c.collab.pending && !c.ed.busy && c.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
    }
  }
  await quiet()
  b.ed.input.lastSel = caret('0.0.0.0', 1)
  a.ed.input.lastSel = caret('0.0.0.0')
  a.ed.tableOp('delRow')
  await quiet()
  expect(rowsOf(tableAt(b.blocks))).toEqual(['#h i', 'c d'])
  expect(b.ed.input.lastSel?.f.pa).toBe('0.1.0.0')
  // (and cells merged over a hidden row are the same in both, whoever takes it back)
  b.ed.tableOp('rowBelow')
  await quiet()
  a.ed.undo()
  await quiet()
  expect(rowsOf(tableAt(a.blocks))).toEqual(rowsOf(tableAt(b.blocks)))
  expect((await a.xml()).replace(/\s*w:rsid\w*="\w*"/g, '')).toBe((await b.xml()).replace(/\s*w:rsid\w*="\w*"/g, ''))
})

test('any commands in any order: the caret is where it is seen, the file has what is shown, hidden text stays (#325)', async () => {
  let s = 11
  const rnd = (n: number) => (s = (s * 48271) % 2147483647) % n
  const KINDS = ['rowAbove', 'rowBelow', 'colLeft', 'colRight', 'delRow', 'delCol'] as const
  for (let round = 0; round < 24; round++) {
    const rows = [['a b c', '#H1 H2 H3', 'd e f', '#H4 H5 H6'], ['#H1 H2 H3', 'v:a b c', '#^ H5 H6', '^ e f'], ['#v:a b c', '^ e f', 'd v:x g', '#H1 ^ H3', 'h ^ i']][round % 3]
    const d = await open(para('y') + table(...rows) + para('z'))
    const start = await both(d)
    for (let k = 0; k < 7; k++) {
      const t = tableAt(d.blocks)
      if (!t) break
      const cells = gridOf(t).cells.filter((c) => !isHidden(t.rows[c.ri])).map((c) => `1.${c.ri}.${c.ci}.0`)
      if (!cells.length) break
      const [a, b] = [cells[rnd(cells.length)], cells[rnd(cells.length)]]
      const what = rnd(11)
      const [shown, hidden] = [[false, true].map((no) => t.rows.filter((r) => isHidden(r) === no).flatMap((r) => r.cells.flatMap((c) => c.blocks.map(textOf))).filter(Boolean))][0]
      if (what < 6) run(d, a, KINDS[what])
      else if (what === 6) await paste(d, a, 'P Q', 'R S', 'T U')
      else if (what === 7) (pick(d, a, b), d.ed.mergeCells())
      else if (what === 8) (pick(d, a), d.ed.unmergeCell())
      else if (what === 9) take(d, a, b, true)
      else (pick(d, a, b), d.ed.setCellBorders('outer'))
      await d.settle()
      const now = tableAt(d.blocks)
      const f = at(d) ?? d.ed.input.lastSel!.f
      const said = `round ${round}, step ${k}: ${what} at ${a}–${b}`
      expect([said, !!d.ed.para(f.pa)]).toEqual([said, true])
      if (!now) break
      if (f.pa.startsWith('1.')) expect([said, isHidden(now.rows[Number(f.pa.split('.')[1])])]).toEqual([said, false])
      expect([said, ...(await both(d))]).toEqual([said, ...rowsOf(now)])
      const after = [false, true].map((no) => now.rows.filter((r) => isHidden(r) === no).flatMap((r) => r.cells.flatMap((c) => c.blocks.map(textOf))).filter(Boolean))
      // nothing goes from a row that is shown to one that is not, or back; what is hidden goes with its column or a merge alone
      expect([said, after[1].filter((x) => !hidden.includes(x)), after[0].filter((x) => hidden.includes(x))]).toEqual([said, [], []])
      if (what !== 5 && what !== 7) expect([said, after[1]]).toEqual([said, hidden])
      if (what === 7 || what === 8) expect([said, after[0].join().length]).toEqual([said, shown.join().length])
    }
    while (d.ed.canUndo) d.ed.undo()
    expect(await both(d)).toEqual(start)
  }
}, 60_000)

describe('suggesting (#325, #667)', () => {
  const marks = (d: Doc) => tableAt(d.blocks).rows.map((r) => ({ ins: '+', del: '-' })[r.tc?.k as 'ins'] ?? '.').join('')
  const decided = async (d: Doc, accept: boolean) => {
    const again = await d.reopen()
    docs.push(again)
    await again.ed.reviewAll(accept)
    await again.settle()
    expect(await again.xml()).not.toMatch(/<w:(ins|del) /)
    return both(again)
  }

  test('the row put in is the one marked, wherever hidden rows put it', async () => {
    const d = await open(table('v:m 1', '#^ 2', 'c d') + para('z'))
    d.ed.tracking = true
    run(d, '0.0.0.0', 'rowBelow')
    expect(marks(d)).toBe('..+.')
    expect(await decided(d, false)).toEqual(['m 1', '#2', 'c d'])
    expect(await decided(d, true)).toEqual(['m 1', '#2', ' ', 'c d'])
  })

  test('so are the rows a table grows by when cells are pasted, above the hidden ones at its end', async () => {
    const d = await open(table('a b', '#h i', '#j k') + para('z'))
    d.ed.tracking = true
    await paste(d, '0.0.0.0', '1 2 3', '4 5 6')
    expect(marks(d)).toBe('.+..')
    expect(await decided(d, false)).toEqual(['a b', '#h i', '#j k'])
    expect(await decided(d, true)).toEqual(['1 2 3', '4 5 6', '#h i ', '#j k '])
  })

  test('a deleted row takes the cell along that goes on in hidden rows only, and its text is struck out', async () => {
    const d = await open(table('a b', 'v:m 1', '#^ 2', 'c d') + para('z'))
    d.ed.tracking = true
    expect(run(d, '0.1.0.0', 'delRow')).toBe('0.3.0.0')
    expect(marks(d)).toBe('.-..')
    expect([...(await d.xml()).matchAll(/<w:delText[^>]*>([^<]*)/g)].map((m) => m[1])).toEqual(['m', '1'])
    expect(await decided(d, true)).toEqual(['a b', '# 2', 'c d'])
    expect(await decided(d, false)).toEqual(['a b', 'm 1', '#2', 'c d'])
  })

  test('a hidden row shown for a merged cell stays so when the column of that cell goes', async () => {
    const d = await open(table('a b', '#v:m 1', '^ 2') + para('z'))
    d.ed.tracking = true
    run(d, '0.0.0.0', 'delCol')
    expect(await decided(d, true)).toEqual(['b', '1', '2'])
    expect(await decided(d, false)).toEqual(['a b', 'm 1', '2'])
  })
})

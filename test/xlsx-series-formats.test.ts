/** the formats of the cells a series fills: those of its source cells in turn, as in a copy (#714) */
import { expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { SheetOp } from '../src/core/xlsx/types'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

// style 1: a yellow fill, 2: `0.00`, 3: `0%`, 4: bold, 5: a date, 6: another date
const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="170" formatCode="d mmm yyyy"/><numFmt numFmtId="171" formatCode="yyyy-mm-dd"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills><borders count="1"><border/></borders>' +
  '<cellXfs count="7"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="2" borderId="0" applyFill="1"/><xf numFmtId="2" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/><xf numFmtId="9" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" applyFont="1"/><xf numFmtId="170" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/><xf numFmtId="171" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs></styleSheet>'
const s = (style: number, v: number | string): CellSpec => ({ s: style, v })
const fill = (len: number, to: number, more: Partial<Extract<SheetOp, { op: 'fill' }>> = {}): SheetOp => ({ op: 'fill', range: { r0: 0, c0: 0, r1: to, c1: 0 }, dir: 'down', mode: 'auto', src: { r0: 0, c0: 0, r1: len - 1, c1: 0 }, ...more })
const open = async (grid: (CellSpec | null)[][], tail?: string, raw = '') => openBook(await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows(grid) + raw, tail }] }))
type Book = Awaited<ReturnType<typeof open>>

/** the cells of column A, or of row 1, in the saved file: `text|style` */
const saved = async (o: Book, by: 'column' | 'row' = 'column') => {
  const again = await openBook((await o.save()).blob)
  const xml = await (await again.save()).text('xl/worksheets/sheet1.xml')
  const refs = [...xml.matchAll(/<c r="([A-Z]+)(\d+)"([^>]*?)\/?>/g)].filter((m) => (by === 'row' ? m[2] === '1' : m[1] === 'A'))
  return Promise.all(refs.map(async (m) => `${await again.shown(0, Number(m[2]) - 1, m[1].charCodeAt(0) - 65)}|${/ s="(\d+)"/.exec(m[3])?.[1] ?? 0}`))
}
const filled = async (cells: CellSpec[], n: number, more: Parameters<typeof fill>[2] = {}) => {
  const o = await open(cells.map((c) => [c]))
  await o.engine.call('xlsx.sheetOp', [0, fill(cells.length, n - 1, more)])
  return (await saved(o)).join(' ')
}

test('numbers: bands of rows go on, and each number format has its turn', async () => {
  expect(await filled([s(1, 1), 2], 6)).toBe('1|1 2|0 3|1 4|0 5|1 6|0')
  expect(await filled([s(2, 1), s(3, 2)], 4)).toBe('1.00|2 200%|3 3.00|2 400%|3')
  expect(await filled([s(1, 1), 2, s(4, 3)], 7)).toBe('1|1 2|0 3|4 4|1 5|0 6|4 7|1')
  expect(await filled([s(1, 1), 2], 6, { mode: 'series' })).toBe('1|1 2|0 3|1 4|0 5|1 6|0')
})

test('texts, names, quarters, ordinals and dates by months too', async () => {
  expect(await filled([s(4, 'Item 1'), 'Item 2'], 4)).toBe('Item 1|4 Item 2|0 Item 3|4 Item 4|0')
  expect(await filled([s(1, 'Mon'), 'Tue'], 4)).toBe('Mon|1 Tue|0 Wed|1 Thu|0')
  expect(await filled([s(1, 'Q3'), 'Q4'], 4)).toBe('Q3|1 Q4|0 Q1|1 Q2|0')
  expect(await filled([s(1, '1st'), '2nd'], 4)).toBe('1st|1 2nd|0 3rd|1 4th|0')
  // 15 Jan and 15 Feb 2026
  expect(await filled([s(5, 46037), s(6, 46068)], 4)).toBe('15 Jan 2026|5 2026-02-15|6 15 Mar 2026|5 2026-04-15|6')
})

test('one source cell gives its format to all, and a block that is repeated is as before', async () => {
  expect(await filled([s(1, 'Item 1')], 3)).toBe('Item 1|1 Item 2|1 Item 3|1')
  expect(await filled([s(1, 1)], 3)).toBe('1|1 1|1 1|1')
  expect(await filled([s(1, 'a'), 'b'], 5)).toBe('a|1 b|0 a|1 b|0 a|1')
})

test('dates stored as dates beside dates stored as numbers: each keeps its format', async () => {
  const o = await open([], '', '<row r="1"><c r="A1" s="5" t="d"><v>2026-01-01</v></c></row><row r="2"><c r="A2" s="6"><v>46024</v></c></row>')
  await o.engine.call('xlsx.sheetOp', [0, fill(2, 3)])
  expect((await saved(o)).join(' ')).toBe('1 Jan 2026|5 2026-01-02|6 3 Jan 2026|5 2026-01-04|6')
  const p = await open([], '', '<row r="1"><c r="A1" s="6"><v>46023</v></c></row><row r="2"><c r="A2" s="5" t="d"><v>2026-01-02</v></c></row>')
  await p.engine.call('xlsx.sheetOp', [0, fill(2, 3)])
  expect((await saved(p)).join(' ')).toBe('2026-01-01|6 2 Jan 2026|5 2026-01-03|6 4 Jan 2026|5')
})

test('to the right, and over a merged cell and rows a filter hides', async () => {
  const o = await open([[s(1, 1), 2]])
  await o.engine.call('xlsx.sheetOp', [0, { op: 'fill', range: { r0: 0, c0: 0, r1: 0, c1: 4 }, dir: 'right', mode: 'auto', src: { r0: 0, c0: 0, r1: 0, c1: 1 } }])
  expect((await saved(o, 'row')).join(' ')).toBe('1|1 2|0 3|1 4|0 5|1')
  // (the covered cell counts, as on main: the value and the format after it are those of its place)
  const m = await open([[s(1, 1)], [2]], '<mergeCells count="1"><mergeCell ref="A3:A4"/></mergeCells>')
  await m.engine.call('xlsx.sheetOp', [0, fill(2, 5)])
  expect((await saved(m)).filter((x) => !x.startsWith('|')).join(' ')).toBe('1|1 2|0 3|1 5|1 6|0')
  // rows 4 and 5 are hidden by the filter: the bands run over the rows shown
  const cells = rows([['n'], [s(1, 1)], [2], [7], [7]]).replace(/<row r="([45])">/g, '<row r="$1" hidden="1">')
  const f = await open([], '<autoFilter ref="A1:A7"><filterColumn colId="0"><filters blank="1"><filter val="1"/><filter val="2"/></filters></filterColumn></autoFilter>', cells)
  await f.engine.call('xlsx.sheetOp', [0, { op: 'fill', range: { r0: 1, c0: 0, r1: 6, c1: 0 }, dir: 'down', mode: 'auto', src: { r0: 1, c0: 0, r1: 2, c1: 0 } }])
  expect((await saved(f)).join(' ')).toBe('n|0 1|1 2|0 7|0 7|0 3|1 4|0')
})

test('undo and redo; in a room every copy has the same formats', async () => {
  const file = await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows([[s(1, 1)], [2], [s(4, 'x')]]) }] })
  const hub = new CollabHub()
  const join = async (name: string) => {
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'r', user: { name } }) }
  }
  const [a, b] = [await join('Ann'), await join('Bo')]
  const both = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) break
    }
    const cells = await Promise.all([a, b].map(async (x) => (await x.client.call('xlsx.block', 0, 0, 10)).rows.map((r) => r.cells[0]?.slice(1, 3).join('|'))))
    expect(cells[1]).toEqual(cells[0])
    return cells[0].slice(0, 5)
  }
  const start = await both()
  await a.client.call('xlsx.sheetOp', 0, fill(2, 4))
  const after = await both()
  const [band, plain] = [after[0]!.split('|')[1], after[1]!.split('|')[1]]
  expect(band).not.toBe(plain)
  expect(after).toEqual([`1|${band}`, `2|${plain}`, `3|${band}`, `4|${plain}`, `5|${band}`])
  await a.client.call('xlsx.undo')
  expect((await both()).slice(0, 3)).toEqual(start.slice(0, 3))
  await a.client.call('xlsx.redo')
  expect(await both()).toEqual(after)
  for (const x of [a, b]) {
    x.collab.close()
    x.client.destroy()
  }
})

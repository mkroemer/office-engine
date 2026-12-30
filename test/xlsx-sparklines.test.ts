import { expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { rowsToXlsx } from '../src/core/convert'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { rebuildZip } from '../src/core/zipwrite'
import { sparklineShapes, sparklineSvg, type SheetSparklines } from '../src/core/xlsx/sparkline'
import { workbookPages } from '../src/core/xlsx/draw'
import type { DrawItem } from '../src/core/draw/types'
import { byCell } from '../src/react/xlsx/sparklines'

// Sparklines of a sheet (#255)

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'

const line = (f: string, at: string) => `<x14:sparkline><xm:f>${f}</xm:f><xm:sqref>${at}</xm:sqref></x14:sparkline>`
const group = (attrs: string, lines: string, more = '') =>
  `<x14:sparklineGroup ${attrs}><x14:colorSeries rgb="FF376092"/><x14:colorNegative rgb="FFD00000"/><x14:colorHigh rgb="FF00B050"/>${more}<x14:sparklines>${lines}</x14:sparklines></x14:sparklineGroup>`

async function open(groups: string, rows: (string | number)[][]) {
  const base = await rowsToXlsx(rows.map((r) => r.map(String)), 'Data')
  const zip = await ZipArchive.open(new BlobSource(base))
  const ext = `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}">${groups}</x14:sparklineGroups></ext></extLst>`
  const sheet = (await zip.text('xl/worksheets/sheet1.xml')).replace('</worksheet>', `${ext}</worksheet>`)
  const engine = new Engine(() => {})
  await engine.open(await rebuildZip(zip, new Map([['xl/worksheets/sheet1.xml', sheet]]), base.type), {})
  const read = async () => (await engine.call('xlsx.sparklines', [0])) as SheetSparklines
  return { engine, read }
}

test('line, column and win/loss sparklines are read with their values and colors', async () => {
  const { read } = await open(
    group('displayEmptyCellsAs="gap"', line('Data!A1:D1', 'F1')) + group('type="column" high="1" negative="1"', line('Data!A2:D2', 'F2')) + group('type="stacked" negative="1"', line('A2:D2', 'F3')),
    [[1, 2, '', 4], [3, -1, 5, 0]],
  )
  const { styles, list } = await read()
  expect(styles.map((s) => s.type)).toEqual(['line', 'column', 'stacked'])
  expect(styles[1].colors).toMatchObject({ series: '#376092', negative: '#d00000', high: '#00b050' })
  expect(list.map((s) => [s.r, s.c, s.values])).toEqual([[0, 5, [1, 2, null, 4]], [1, 5, [3, -1, 5, 0]], [2, 5, [3, -1, 5, 0]]])
  expect([list[1].min, list[1].max]).toEqual([-1, 5])
  // columns: the negative one in its color and under the axis, the highest in the highest's
  const bars = sparklineShapes(list[1], styles[1], 80, 20).filter((p) => p.t === 'rect')
  expect(bars.map((b) => b.t === 'rect' && b.color)).toEqual(['#376092', '#d00000', '#00b050', '#376092'])
  const [up, down] = bars as { y: number; h: number }[]
  expect(down.y).toBeCloseTo(up.y + up.h, 5)
  // win / loss: all as tall, up or down of the middle, and nothing for zero
  const wins = sparklineShapes(list[2], styles[2], 80, 20).filter((p) => p.t === 'rect') as { y: number; h: number }[]
  expect(wins.map((w) => [w.y, w.h])).toEqual([[1, 9], [10, 9], [1, 9]])
})

test('empty cells are a gap, zero or passed over, and hidden ones are left out', async () => {
  const lines = async (attrs: string) => {
    const { read } = await open(group(attrs, line('Data!A1:E1', 'G1')), [[1, 2, '', 4, 5]])
    const { styles, list } = await read()
    return { values: list[0].values, runs: sparklineShapes(list[0], styles[0], 100, 20).filter((p) => p.t === 'line').map((p) => p.t === 'line' && p.points.length) }
  }
  expect(await lines('displayEmptyCellsAs="gap"')).toEqual({ values: [1, 2, null, 4, 5], runs: [2, 2] })
  expect(await lines('displayEmptyCellsAs="span"')).toEqual({ values: [1, 2, null, 4, 5], runs: [4] })
  expect(await lines('')).toEqual({ values: [1, 2, 0, 4, 5], runs: [5] })

  const { engine, read } = await open(group('', line('Data!A1:D1', 'F1')), [[1, 2, 3, 4]])
  await engine.call('xlsx.sheetOp', [0, { op: 'hideCols', a: 1, b: 1, hidden: true }])
  expect((await read()).list[0].values).toEqual([1, 3, 4])
})

test('a group shares its scale, or has one set by hand', async () => {
  const both = line('Data!A1:B1', 'D1') + line('Data!A2:B2', 'D2')
  const scales = async (attrs: string) => (await (await open(group(attrs, both), [[1, 2], [10, 20]])).read()).list.map((s) => [s.min, s.max])
  expect(await scales('')).toEqual([[1, 2], [10, 20]])
  expect(await scales('minAxisType="group" maxAxisType="group"')).toEqual([[1, 20], [1, 20]])
  expect(await scales('minAxisType="custom" manualMin="0" maxAxisType="custom" manualMax="100"')).toEqual([[0, 100], [0, 100]])
})

test('a date axis places the values by their dates', async () => {
  // the dates are serials: days 1, 2 and 5
  const { read } = await open(group('dateAxis="1"', line('Data!A1:C1', 'E1'), '<xm:f>Data!A2:C2</xm:f>'), [[7, 8, 9], [46000, 46001, 46004]])
  const [s] = (await read()).list
  expect([s.x, s.slots, s.values]).toEqual([[0, 1, 4], 5, [7, 8, 9]])
})

test('sparklines follow their cells: values edited, rows put in, undone', async () => {
  const { engine, read } = await open(group('', line('Data!A1:C1', 'E1')), [[1, 2, 3]])
  await engine.call('xlsx.set', [0, [{ r: 0, c: 1, input: '9' }]])
  expect((await read()).list[0].values).toEqual([1, 9, 3])
  await engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 2 }])
  expect((await read()).list.map((s) => [s.r, s.c, s.values])).toEqual([[2, 4, [1, 9, 3]]])
  await engine.call('xlsx.undo', [])
  expect((await read()).list[0].r).toBe(0)
})

test('a copy of a sheet has its sparklines, of its own cells, and a sheet renamed is still found', async () => {
  const { engine, read } = await open(group('', line('Data!A1:C1', 'E1')), [[1, 2, 3]])
  await engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
  await engine.call('xlsx.set', [1, [{ r: 0, c: 0, input: '7' }]])
  expect((await engine.call('xlsx.sparklines', [1]) as SheetSparklines).list.map((s) => s.values)).toEqual([[7, 2, 3]])
  expect((await read()).list[0].values).toEqual([1, 2, 3])
  await engine.call('xlsx.bookOp', [{ op: 'rename', index: 0, name: 'Figures of May' }])
  expect((await read()).list[0].values).toEqual([1, 2, 3])
})

test('a sparkline of another sheet that is not there, or of too many cells, is not drawn', async () => {
  const { read } = await open(group('', line('None!A1:C1', 'E1') + line('Data!A:A', 'E2') + line('Data!A1:C1', 'E3')), Array.from({ length: 5000 }, () => [1, 2, 3]))
  expect((await read()).list.map((s) => s.r)).toEqual([2])
})

test('a page has the sparklines of its cells, also past the last filled one', async () => {
  const { engine } = await open(group('type="column"', line('Data!A1:C1', 'H3'), ''), [[1, 2, 3]])
  const e = engine as unknown as { need(x: unknown): never; xlsx: unknown; sheetDrawOptions(): never }
  const { pages } = await workbookPages(e.need(e.xlsx), [0], e.sheetDrawOptions())
  const walk = (items: DrawItem[], out: DrawItem[] = []): DrawItem[] => {
    for (const i of items) {
      out.push(i)
      if (i.t === 'group') walk(i.items, out)
    }
    return out
  }
  const bars = walk(pages[0].items).filter((i) => i.t === 'path' && i.fill?.t === 'color' && i.fill.color.r === 0x37 && i.fill.color.b === 0x92)
  expect(bars.length).toBe(3)
})

test('the picture of a sparkline is an SVG of the size of its cell', async () => {
  const { read } = await open(group('markers="1"', line('Data!A1:C1', 'E1')), [[1, 2, 3]])
  const { styles, list } = await read()
  const svg = sparklineSvg(list[0], styles[0], 64, 19)
  expect(svg).toContain('width="64" height="19"')
  expect(svg.match(/<polyline/g)?.length).toBe(1)
  expect(svg.match(/<rect/g)?.length).toBe(3)
})

test('the largest numbers there are still give places on the page', async () => {
  const { engine, read } = await open(group('type="column"', line('Data!A1:C1', 'E1')) + group('', line('Data!A1:C1', 'F1')), [[-1e308, 0, 1e308]])
  const { styles, list } = await read()
  const numbers = list.flatMap((s) => sparklineShapes(s, styles[s.s], 80, 20).flatMap((p) => Object.values(p).flat(3).filter((v) => typeof v === 'number' || v === null)))
  expect(numbers.length).toBeGreaterThan(0)
  expect(numbers.every((v) => Number.isFinite(v))).toBe(true)
  const e = engine as unknown as { need(x: unknown): never; xlsx: unknown; sheetDrawOptions(): never }
  const { pages } = await workbookPages(e.need(e.xlsx), [0], e.sheetDrawOptions())
  // (what is not a finite number is written as null)
  expect(JSON.stringify(pages[0].items, (_, v) => (typeof v === 'number' && !Number.isFinite(v) ? 'NOT A NUMBER' : v))).not.toContain('NOT A NUMBER')
})

test('a sheet without sparklines is the same answer every time, so that nothing is drawn anew', () => {
  expect(byCell({ styles: [], list: [] })).toBe(byCell({ styles: [], list: [] }))
})

test('the cells of a sparkline are found in a row with gaps, wherever they are in it', async () => {
  const { read } = await open(group('displayEmptyCellsAs="gap"', line('Data!C1:F1', 'H1') + line('Data!A1:B1', 'H2') + line('Data!G1:H1', 'H3')), [[1, '', 3, '', 5, 6, 7]])
  expect((await read()).list.map((s) => s.values)).toEqual([[3, null, 5, 6], [1, null], [7, null]])
})

test('a name that stands for one range is read, a computed one is not', async () => {
  const base = await rowsToXlsx([['1', '2', '3']], 'Data')
  const zip = await ZipArchive.open(new BlobSource(base))
  const names = `<definedNames><definedName name="Sales">Data!$A$1:$C$1</definedName><definedName name="Moving">OFFSET(Data!$A$1,0,0,1,3)</definedName></definedNames>`
  const book = (await zip.text('xl/workbook.xml')).replace('</sheets>', `</sheets>${names}`)
  const ext = `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}">${group('', line('Sales', 'E1') + line('Moving', 'F1'))}</x14:sparklineGroups></ext></extLst>`
  const sheet = (await zip.text('xl/worksheets/sheet1.xml')).replace('</worksheet>', `${ext}</worksheet>`)
  const engine = new Engine(() => {})
  await engine.open(await rebuildZip(zip, new Map([['xl/workbook.xml', book], ['xl/worksheets/sheet1.xml', sheet]]), base.type), {})
  const { list } = (await engine.call('xlsx.sparklines', [0])) as SheetSparklines
  expect(list.map((s) => [s.c, s.values])).toEqual([[4, [1, 2, 3]]])
})

test('columns that are all alike are drawn as columns', () => {
  const style = { type: 'column', colors: { series: '#000000' } } as any
  const bars = sparklineShapes({ r: 0, c: 0, s: 0, values: [5, 5, 5], min: 5, max: 5 } as any, style, 80, 20).filter((p) => p.t === 'rect') as { h: number }[]
  expect(bars.map((b) => b.h > 10)).toEqual([true, true, true])
})

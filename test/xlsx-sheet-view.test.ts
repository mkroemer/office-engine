/** How a sheet and its tabs are shown: hidden sheets and sheet names (#364) */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { sheetName, sheetNameFault } from '../src/core/names'
import type { PortableItem, PortablePages } from '../src/core/draw/portable'
import { DocumentClient } from '../src/core/worker/client'
import type { BlockOut } from '../src/core/xlsx/types'
import { testFont } from './font-builder'
import { book, openBook, rows, unzip } from './xlsx-builder'
import { chartBook } from './xlsx-chartsheet'

const two = () => book({ view: 'activeTab="0"', sheets: [{ name: 'One', rows: rows([[1]]) }, { name: 'Two', rows: rows([[{ f: 'One!A1+1', v: 2 }]]) }] })

async function room(src: Blob) {
  const hub = new CollabHub()
  const copies = await Promise.all(
    [0, 1].map(async (i) => {
      const client = await DocumentClient.open(src, { worker: false })
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 5 * (i + 1)), room: 'x', user: { name: `u${i}` } }) }
    }),
  )
  const settle = async () => {
    const cs: Collab[] = copies.map((c) => c.collab)
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      await Promise.all(cs.map((c) => c.session.idle()))
      if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  await settle()
  return { a: copies[0].client, b: copies[1].client, settle, sheets: async (c: DocumentClient) => (await unzip(await c.call('save'))).text('xl/workbook.xml') }
}

describe('sheet names (#364)', () => {
  test('what Excel does not take is told; names made from files are changed to fit', () => {
    for (const [name, fault] of [['', 'empty'], ['  ', 'empty'], ['x'.repeat(32), 'long'], ['😀'.repeat(16), 'long'], ['a:b', 'chars'], ['x/y', 'chars'], ['n[1]', 'chars'], ["'a", 'quote'], ["a'", 'quote'], ['history', 'reserved']] as const)
      expect([name, sheetNameFault(name)]).toEqual([name, fault])
    for (const ok of ['x'.repeat(31), "it's", ' padded ', 'History 2', '😀'.repeat(15)]) expect(sheetNameFault(ok)).toBeUndefined()
    expect(sheetName('History')).toBe('History_')
    expect(sheetNameFault(sheetName('History'))).toBeUndefined()
  })

  test('the API refuses them, for a rename and a new sheet, and changes nothing', async () => {
    const o = await openBook(await two())
    for (const name of ['a:b', 'History', "'x", 'x'.repeat(40), 'TWO']) await expect(o.engine.call('xlsx.bookOp', [{ op: 'rename', index: 0, name }])).rejects.toThrow('Invalid sheet name')
    await expect(o.engine.call('xlsx.bookOp', [{ op: 'add', name: 'a?b' }])).rejects.toThrow('Invalid sheet name')
    expect(await (await o.save()).text('xl/workbook.xml')).toContain('name="One"')
    const r = await room(await two())
    await expect(r.a.call('xlsx.bookOp', { op: 'rename', index: 0, name: 'a:b' })).rejects.toThrow('Invalid sheet name')
    await r.settle()
    expect(await r.sheets(r.b)).toContain('name="One"')
  })
})

describe('hidden sheets (#364)', () => {
  test('hidden and shown in the file; the last one that shows stays; the workbook opens on one that shows', async () => {
    const o = await openBook(await two())
    await o.engine.call('xlsx.bookOp', [{ op: 'hide', index: 0, hidden: true }])
    await expect(o.engine.call('xlsx.bookOp', [{ op: 'hide', index: 1, hidden: true }])).rejects.toThrow('not hidden')
    const saved = await o.save()
    const xml = await saved.text('xl/workbook.xml')
    expect(xml).toMatch(/name="One"[^>]*state="hidden"/)
    expect(xml).toContain('activeTab="1"')
    const again = await openBook(saved.blob, 1)
    expect(again.info.xlsx.sheets.map((s: any) => s.hidden)).toEqual([true, false])
    expect(await again.shown(1, 0, 0)).toBe('2')
    await again.engine.call('xlsx.bookOp', [{ op: 'hide', index: 0, hidden: false }])
    expect(await (await again.save()).text('xl/workbook.xml')).not.toContain('state=')
  })

  test('in a room every copy hides alike, also when two hide the last two shown at once', async () => {
    const r = await room(await two())
    await r.a.call('xlsx.bookOp', { op: 'hide', index: 0, hidden: true })
    await r.settle()
    expect(await r.sheets(r.b)).toMatch(/name="One"[^>]*state="hidden"/)
    await r.b.call('xlsx.bookOp', { op: 'hide', index: 0, hidden: false })
    await r.settle()
    expect(await r.sheets(r.a)).not.toContain('state=')
    await Promise.allSettled([r.a.call('xlsx.bookOp', { op: 'hide', index: 0, hidden: true }), r.b.call('xlsx.bookOp', { op: 'hide', index: 1, hidden: true })])
    await r.settle()
    const [a, b] = [await r.sheets(r.a), await r.sheets(r.b)]
    expect(a).toBe(b)
    expect(a.match(/state="hidden"/g)).toHaveLength(1)
  })

  test('in a room a step taken back after a sheet was hidden leaves it hidden, on every copy', async () => {
    const r = await room(await two())
    await r.a.call('xlsx.sheetOp', 1, { op: 'insertRows', at: 0, n: 1 })
    await r.settle()
    await r.b.call('xlsx.bookOp', { op: 'hide', index: 1, hidden: true })
    await r.settle()
    await r.a.call('xlsx.undo')
    await r.settle()
    const [a, b] = [await r.sheets(r.a), await r.sheets(r.b)]
    expect(a).toBe(b)
    expect(a).toMatch(/name="Two"[^>]*state="hidden"/)
  })
})

describe('the view a sheet was saved with (#195)', () => {
  const VIEW = '<sheetViews><sheetView zoomScale="200" showZeros="0" showRowColHeaders="0" workbookViewId="0"/></sheetViews>'
  const rule = '<conditionalFormatting sqref="A1:E1"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>'
  // 0, a formula's 0, 5, the text 0, a 0 that its format shows as a word
  const zeros = () =>
    book({
      styles: '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="0;0;&quot;nil&quot;"/></numFmts><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>',
      sheets: [{ name: 'S', head: VIEW, rows: rows([[0, { f: '1-1', v: 0 }, 5, '0', { s: 1, v: 0 }, 0]]), tail: rule }],
    })
  const hidden = async (o: Awaited<ReturnType<typeof openBook>>) => {
    const b = (await o.engine.call('xlsx.block', [0, 0, 1])) as BlockOut
    return [0, 1, 2, 3, 4, 5].map((c) => !!b.rows[0].cf?.find(([c0, c1]) => c0 <= c && c <= c1)?.[2].hide)
  }

  test('zeros are hidden in what is drawn, under a rule or not; the values stay', async () => {
    const o = await openBook(await zeros())
    expect(o.events.find((e) => e.event === 'xlsx:progress')!.data).toMatchObject({ zoom: 2, headings: false })
    expect(await hidden(o)).toEqual([true, true, false, false, true, true])
    // (the bar of the rule stays where the value is hidden)
    expect(((await o.engine.call('xlsx.block', [0, 0, 1])) as BlockOut).rows[0].cf![0][2].bar).toBeDefined()
    expect(await o.shown(0, 0, 0)).toBe('0')
    expect(await (await (o.engine.call('xlsx.text', [0, ',']) as Promise<Blob>)).text()).toContain('0,0,5,0,nil,0')
  })

  test('nor do they reach the pages of a PDF', async () => {
    const o = await openBook(await zeros())
    await o.engine.call('fonts.set', [[{ family: 'Calibri', src: testFont({ family: 'Calibri', advance: 500, space: 250 }) }]])
    const out = (await o.engine.call('pages', [{}])) as PortablePages
    const texts: string[] = []
    const walk = (items: PortableItem[]) => items.forEach((it) => (it.t === 'group' ? walk(it.items) : it.t === 'text' && texts.push(it.text)))
    out.pages.forEach((p) => walk(p.items))
    expect(texts).toEqual(['5', '0'])
  })

  test('an edit that writes the sheet view keeps what it says', async () => {
    const o = await openBook(await zeros())
    await o.engine.call('xlsx.sheetOp', [0, { op: 'freeze', rows: 1, cols: 0 }])
    const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
    for (const a of ['zoomScale="200"', 'showZeros="0"', 'showRowColHeaders="0"', 'state="frozen"']) expect(xml).toContain(a)
  })
})

describe('the tabs: their colors and the chart sheets (#196)', () => {
  const meta = async (src: Blob) => (await openBook(src)) as Awaited<ReturnType<typeof openBook>>
  const before = (res: any) => res.chartSheets.map((c: any) => c.before)

  test('colors are read, theme and tint too; a chart sheet is told apart from the sheets, with its chart', async () => {
    const wb = await meta(await chartBook())
    expect(wb.info.xlsx.sheets.map((s: any) => [s.name, s.tabColor])).toEqual([
      ['Data', '#7030a0'],
      ['Notes', expect.stringMatching(/^#[0-9a-f]{6}$/)],
    ])
    expect(wb.info.xlsx.chartSheets).toEqual([{ name: 'Graph', path: 'xl/chartsheets/sheet2.xml', before: 1, hidden: false, tabColor: '#ffc000' }])
    expect(wb.info.xlsx.activeChart).toBeUndefined()
    const chart: any = await wb.engine.call('xlsx.chartSheet', ['xl/chartsheets/sheet2.xml'])
    expect(chart).toMatchObject({ kind: 'chart', chart: 'column' })
    expect(chart.model).toBeTruthy()
    // (no other part is read this way)
    expect(await wb.engine.call('xlsx.chartSheet', ['xl/worksheets/sheet1.xml'])).toBeNull()
  })

  test('a file saved on a chart sheet says so', async () => {
    const wb = await meta(await chartBook('activeTab="1"'))
    expect(wb.info.xlsx.activeChart).toBe('xl/chartsheets/sheet2.xml')
  })

  test('the chart sheet keeps its place as sheets are added, copied, moved and deleted', async () => {
    const wb = await meta(await chartBook())
    const op = (o: object) => wb.engine.call('xlsx.bookOp', [o]) as Promise<any>
    expect(before(await op({ op: 'add', after: 0, name: 'New' }))).toEqual([2])
    expect(before(await op({ op: 'delete', index: 1 }))).toEqual([1])
    const copy = await op({ op: 'duplicate', index: 0 })
    expect(before(copy)).toEqual([2])
    expect(copy.sheets[1].tabColor).toBe('#7030a0')
    // (moved past it: the chart sheet is then before the others)
    expect(before(await op({ op: 'move', from: 2, to: 0 }))).toEqual([3])
    await expect(op({ op: 'rename', index: 0, name: 'graph' })).rejects.toThrow('Invalid sheet name')
    const saved = await wb.save()
    const list = (await saved.text('xl/workbook.xml')).match(/<sheet name="[^"]*"/g)
    expect(list).toEqual(['<sheet name="Notes"', '<sheet name="Data"', '<sheet name="Data (2)"', '<sheet name="Graph"'])
  })
})

test('the sheet the workbook was saved on stays that sheet as sheets are moved, copied and deleted', async () => {
  const wb = await openBook(await book({ view: 'activeTab="1"', sheets: ['A', 'B', 'C'].map((name) => ({ name, rows: rows([[1]]) })) }))
  const active = () => {
    const of = (wb.engine as any).xlsx
    return of.sheets[of.meta().active]?.name
  }
  expect(active()).toBe('B')
  await wb.engine.call('xlsx.bookOp', [{ op: 'move', from: 1, to: 2 }])
  expect(active()).toBe('B')
  await wb.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
  expect(active()).toBe('B')
  await wb.engine.call('xlsx.bookOp', [{ op: 'delete', index: 0 }])
  expect(active()).toBe('B')
  await wb.engine.call('xlsx.bookOp', [{ op: 'delete', index: 2 }])
  expect(active()).toBeUndefined()
})

test('hiding and showing a sheet leave the earlier steps to undo, on that sheet and on another', async () => {
  const src = await book({ sheets: [{ name: 'A', rows: rows([[1], [2]]) }, { name: 'B', rows: rows([[{ f: 'A!A2*2', v: 4 }]]) }], names: '<definedName name="N">A!$A$2</definedName>' })
  const wb = await openBook(src)
  await wb.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 1 }])
  await wb.set(0, 'B1', 'x')
  await wb.engine.call('xlsx.bookOp', [{ op: 'hide', index: 0, hidden: true }])
  await wb.engine.call('xlsx.undo', [])
  await wb.engine.call('xlsx.undo', [])
  await wb.engine.call('xlsx.redo', [])
  const out = await wb.save()
  const xml = await out.text('xl/workbook.xml')
  // the sheet is still hidden, the rows are as they were and put in again, the name with them
  expect(xml).toMatch(/<sheet [^>]*name="A"[^>]*state="hidden"/)
  expect(xml).toContain('A!$A$3')
  expect(await out.text('xl/worksheets/sheet1.xml')).not.toContain('>x<')
  expect(await out.text('xl/worksheets/sheet2.xml')).toContain('A!A3*2')
})

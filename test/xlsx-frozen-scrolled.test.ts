/** Rows frozen in a sheet that was saved scrolled down (`<sheetView topLeftCell>`): written, read, moved (#626) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { xlsxDigest } from '../src/collab/xlsx-worker'
import { FontBook } from '../src/core/font/book'
import { openSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { workbookPages } from '../src/core/xlsx/draw'
import type { XlsxEditor } from '../src/core/xlsx/editor'
import { panesRead, shiftPanes } from '../src/core/xlsx/panes'
import { ZipArchive } from '../src/core/zip'
import { Axis } from '../src/react/xlsx/axis'
import { book, openBook, rows } from './xlsx-builder'

const items = Array.from({ length: 60 }, (_, i) => [`Item ${i + 1}`, i + 1])
const open = async (view: string) => openBook(await book({ sheets: [{ name: 'S', head: `<sheetViews>${view}</sheetViews>`, rows: rows(items) }] }))
const op = (o: Awaited<ReturnType<typeof open>>, x: object) => o.engine.call('xlsx.sheetOp', [0, x as never])
const viewOf = async (o: Awaited<ReturnType<typeof open>>) => /<sheetViews>.*?<\/sheetViews>/.exec(await (await o.save()).text('xl/worksheets/sheet1.xml'))?.[0]
const frozen = (o: Awaited<ReturnType<typeof open>>) => (o.events.find((e) => e.event === 'xlsx:progress' && e.data.frozen)?.data as { frozen: unknown }).frozen

describe('freezing in a sheet saved scrolled down', () => {
  const SCROLLED = '<sheetView tabSelected="1" workbookViewId="0" topLeftCell="A20"><selection activeCell="A25" sqref="A25"/></sheetView>'
  test('the first row: the view starts at it', async () => {
    const o = await open(SCROLLED)
    await op(o, { op: 'freeze', rows: 1, cols: 0 })
    expect(await viewOf(o)).toBe('<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection activeCell="A25" sqref="A25"/></sheetView></sheetViews>')
  })
  test('columns, and both', async () => {
    const o = await open(SCROLLED.replace('A20', 'F20'))
    await op(o, { op: 'freeze', rows: 2, cols: 1 })
    expect(await viewOf(o)).toContain('workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B3"')
  })
  test('nothing frozen, or frozen and undone: the place it was scrolled to stays', async () => {
    const o = await open(SCROLLED)
    await o.set(0, 'B1', '5')
    expect(await viewOf(o)).toContain('topLeftCell="A20"')
    await op(o, { op: 'freeze', rows: 1, cols: 0 })
    await o.engine.call('xlsx.undo', [])
    expect(await viewOf(o)).toContain('topLeftCell="A20"')
  })
})

describe('a file with rows frozen from another row on', () => {
  const pane = '<sheetView workbookViewId="0" topLeftCell="A20"><pane ySplit="1" topLeftCell="A21" activePane="bottomLeft" state="frozen"/></sheetView>'
  test('are those rows; an edit leaves the view as it is', async () => {
    const o = await open(pane)
    expect(frozen(o)).toEqual({ rows: 20, cols: 0, top: 19 })
    await o.set(0, 'B1', '5')
    expect(await viewOf(o)).toBe(`<sheetViews>${pane}</sheetViews>`)
  })
  test('they move with the rows inserted and deleted above them, also through undo', async () => {
    const o = await open(pane)
    await op(o, { op: 'insertRows', at: 4, n: 2 })
    expect(await viewOf(o)).toContain('topLeftCell="A22"><pane ySplit="1" topLeftCell="A23"')
    await op(o, { op: 'deleteRows', at: 0, n: 10 })
    expect(await viewOf(o)).toContain('topLeftCell="A12"><pane ySplit="1" topLeftCell="A13"')
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.undo', [])
    expect(await viewOf(o)).toBe(`<sheetViews>${pane}</sheetViews>`)
  })
  test('the first row frozen instead, and none', async () => {
    let o = await open(pane)
    await op(o, { op: 'freeze', rows: 20, cols: 0 })
    expect(await viewOf(o)).toBe('<sheetViews><sheetView workbookViewId="0"><pane ySplit="20" topLeftCell="A21" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>')
    o = await open(pane)
    const res = (await op(o, { op: 'freeze', rows: 0, cols: 0 })) as { layout: { frozen: unknown } }
    expect(res.layout.frozen).toEqual({ rows: 0, cols: 0 })
    expect(await viewOf(o)).not.toContain('<pane')
  })
  test('in a room both have the same after rows put in and deleted at the same time, undo and another freeze', async () => {
    const hub = new CollabHub()
    const file = await book({ sheets: [{ name: 'S', head: `<sheetViews>${pane}</sheetViews>`, rows: rows(items) }] })
    const join = async (name: string) => {
      const client = await DocumentClient.open(file, { worker: false })
      await client.call('xlsx.load', 0)
      await Bun.sleep(30)
      const ed = (client as unknown as { engine: { xed(): XlsxEditor } }).engine.xed()
      return { client, ed, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 20), room: 'x', user: { name } }) }
    }
    const [a, b] = [await join('A'), await join('B')]
    const same = async (says: string) => {
      for (let i = 0; i < 300; i++) {
        await Bun.sleep(10)
        await Promise.all([a, b].map((c) => c.collab.session.idle()))
        if ([a, b].every((c) => c.collab.pending === 0 && c.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) break
      }
      expect(await xlsxDigest(a.ed)).toBe(await xlsxDigest(b.ed))
      for (const c of [a, b]) {
        const zip = await ZipArchive.open(await openSource(await c.client.call('save')))
        expect(new TextDecoder().decode(await zip.bytes('xl/worksheets/sheet1.xml'))).toContain(says)
      }
    }
    await same('topLeftCell="A20"><pane ySplit="1" topLeftCell="A21"')
    await Promise.all([a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 4, n: 3 }), b.client.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 10, n: 2 })])
    await same('topLeftCell="A21"><pane ySplit="1" topLeftCell="A22"')
    await a.client.call('xlsx.undo')
    await same('topLeftCell="A18"><pane ySplit="1" topLeftCell="A19"')
    await b.client.call('xlsx.sheetOp', 0, { op: 'freeze', rows: 1, cols: 0 })
    await same('workbookViewId="0"><pane ySplit="1" topLeftCell="A2"')
    for (const c of [a, b]) {
      c.collab.close()
      c.client.destroy()
    }
  })
  test('the PDF has the rows out of view as well', async () => {
    const o = await open(pane)
    const { pages } = await workbookPages((o.engine as unknown as { xlsx: Parameters<typeof workbookPages>[0] }).xlsx, [0], { fonts: new FontBook([]), part: async () => null, date: new Date(0), file: 'book.xlsx', onWarning: () => {} })
    const text = JSON.stringify(pages)
    for (const it of ['Item 1"', 'Item 19"', 'Item 20"', 'Item 60"']) expect(text).toContain(it)
  })
})

test('what a view freezes', () => {
  expect(panesRead('1', undefined, undefined)).toEqual({ rows: 1, cols: 0 })
  expect(panesRead('1', undefined, 'A1')).toEqual({ rows: 1, cols: 0 })
  expect(panesRead('2', '1', 'D20')).toEqual({ rows: 21, cols: 4, top: 19, left: 3 })
  // along an axis that is not frozen the cell only says where the view is scrolled to
  expect(panesRead('1', undefined, 'D1')).toEqual({ rows: 1, cols: 0 })
  expect(panesRead(undefined, '1', 'A20')).toEqual({ rows: 0, cols: 1 })
  expect(panesRead('1', undefined, 'nonsense')).toEqual({ rows: 1, cols: 0 })
  expect(panesRead('5', undefined, 'A1048576').rows).toBeLessThan(1048576)
})

test('panes after rows move: above, among and below them, and all of them deleted', () => {
  const p = { rows: 20, cols: 0, top: 18 }
  expect(shiftPanes(p, 'row', 0, 3)).toEqual({ rows: 23, cols: 0, top: 21 })
  expect(shiftPanes(p, 'row', 19, 1)).toEqual({ rows: 21, cols: 0, top: 18 })
  expect(shiftPanes(p, 'row', 30, 5)).toEqual(p)
  expect(shiftPanes(p, 'row', 10, -9)).toEqual({ rows: 11, cols: 0, top: 10 })
  expect(shiftPanes(p, 'row', 18, -2)).toEqual({ rows: 0, cols: 0 })
  expect(shiftPanes(p, 'col', 0, 3)).toEqual(p)
  expect(shiftPanes({ rows: 2, cols: 0 }, 'row', 0, 1)).toEqual({ rows: 3, cols: 0 })
})

test('an axis whose first rows are out of view: they take no room, the others follow', () => {
  const axis = new Axis(20)
  axis.count = 100
  axis.set(5, 50)
  axis.set(21, 40)
  axis.skip = 19
  expect([0, 5, 18, 19, 21].map((i) => axis.size(i))).toEqual([0, 0, 0, 20, 40])
  expect([0, 19, 20, 22].map((i) => axis.pos(i))).toEqual([0, 0, 20, 80])
  expect([-5, 0, 19, 20, 45].map((px) => axis.index(px))).toEqual([19, 19, 19, 20, 21])
  expect(axis.total()).toBe(81 * 20 + 20)
  // out of view is not hidden: each has the size it has in the sheet
  axis.set(7, 0)
  expect([5, 7, 18, 19].map((i) => [axis.own(i), axis.hidden(i)])).toEqual([[50, false], [0, true], [20, false], [20, false]])
  axis.set(7, 20)
  const all = axis.whole()
  expect([all.size(5), all.pos(19), all.count]).toEqual([50, 19 * 20 + 30, 100])
  axis.skip = 0
  expect([axis.size(5), axis.pos(19)]).toEqual([50, 19 * 20 + 30])
})

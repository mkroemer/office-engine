/** Commands that are several edits are one step of Undo: today's date by a key, rows deleted in blocks (#731) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { SheetOp, XlsxEditResult } from '../src/core/xlsx/types'
import { book, openBook, rows } from './xlsx-builder'

type Call = (method: string, ...args: unknown[]) => Promise<any>
const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="170" formatCode="dd/mm/yyyy"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="170" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>'
/** A1: 5 as `#,##0`, A2: 5 as a day, A3: Text, A4: nothing */
const stamped = () => book({ sheets: [{ name: 'S', rows: '<row r="1"><c r="A1" s="1"><v>5</v></c></row><row r="2"><c r="A2" s="2"><v>5</v></c></row><row r="3"><c r="A3" s="3"/></row>' }], styles: STYLES })
const DAY = { value: 46384, input: '2026-12-28', fmt: 'yyyy-mm-dd' }
const TIME = { value: 0.75, input: '18:00', fmt: 'hh:mm' }

/** the cells of column `c` as they show */
const shown = async (call: Call, n: number, c = 0): Promise<string[]> => {
  const { rows } = await call('xlsx.block', 0, 0, n)
  return Array.from({ length: n }, (_, r) => rows.find((x: any) => x.r === r)?.cells.find((x: any) => x[0] === c)?.[1] ?? '')
}
const callOf = (o: Awaited<ReturnType<typeof openBook>>): Call => (m, ...args) => o.engine.call(m as never, args as never)

describe('a number entered with its format', () => {
  test('is one step: one Undo gives the cell its number and its format back', async () => {
    const call = callOf(await openBook(await stamped()))
    for (const x of [DAY, TIME]) {
      const res = await call('xlsx.set', 0, [{ r: 0, c: 0, ...x }])
      expect((await shown(call, 1))[0]).toBe(x.input)
      expect(res.history).toEqual({ undo: 1, redo: 0 })
      await call('xlsx.undo')
      expect((await shown(call, 1))[0]).toBe('5')
      await call('xlsx.redo')
      expect((await shown(call, 1))[0]).toBe(x.input)
      await call('xlsx.undo')
    }
  })

  test('takes the place of a date format; a Text cell takes the text; without a number the format is not given', async () => {
    const call = callOf(await openBook(await stamped()))
    await call('xlsx.set', 0, [{ r: 1, c: 0, ...TIME }, { r: 2, c: 0, ...DAY }, { r: 3, c: 0, input: '7', fmt: 'yyyy-mm-dd' }])
    expect(await shown(call, 4)).toEqual(['5', '18:00', '2026-12-28', '7'])
    expect((await call('xlsx.cell', 0, 2, 0)).type).toBe('string')
  })
})

/** column A: 1 to `n`, B: a sum that reads over all of them and one that reads its own row */
const list = (n: number) => book({ sheets: [{ name: 'S', rows: rows(Array.from({ length: n }, (_, i) => [i + 1, i ? { f: `A${i + 1}*2`, v: (i + 1) * 2 } : { f: `SUM(A1:A${n})`, v: (n * (n + 1)) / 2 }])) }] })
const del = (at: number, n = 1): SheetOp => ({ op: 'deleteRows', at, n })
/** every second row, the last first */
const BLOCKS = [del(6), del(4), del(2)]

describe('operations made as one', () => {
  test('one Undo takes all of them back, one Redo makes them again, with the edits around them', async () => {
    const o = await openBook(await list(8))
    const call = callOf(o)
    const before = await shown(call, 8, 1)
    await call('xlsx.set', 0, [{ r: 0, c: 0, input: '100' }])
    const start = [await shown(call, 8), await shown(call, 8, 1)]
    const res: XlsxEditResult = await call('xlsx.sheetOps', 0, BLOCKS)
    expect(res.history).toEqual({ undo: 2, redo: 0 })
    expect([...res.earlier!, res].map((x) => (x.relocated as { at: number }).at)).toEqual([6, 4, 2])
    const after = [await shown(call, 8), await shown(call, 8, 1)]
    expect(after[0]).toEqual(['100', '2', '4', '6', '8', '', '', ''])
    expect(after[1]).toEqual(['120', '4', '8', '12', '16', '', '', ''])
    await call('xlsx.set', 0, [{ r: 1, c: 0, input: '50' }])

    await call('xlsx.undo')
    expect([await shown(call, 8), await shown(call, 8, 1)]).toEqual(after)
    const back: XlsxEditResult = await call('xlsx.undo')
    expect([await shown(call, 8), await shown(call, 8, 1)]).toEqual(start)
    expect(back.history).toEqual({ undo: 1, redo: 2 })
    // (told in the order they were taken back: what follows the rows goes through each)
    expect([...back.earlier!, back].map((x) => [(x.relocated as { at: number }).at, (x.relocated as { n: number }).n, x.undone])).toEqual([[2, 1, true], [4, 1, true], [6, 1, true]])
    await call('xlsx.undo')
    expect(await shown(call, 8, 1)).toEqual(before)
    await call('xlsx.redo')
    const again: XlsxEditResult = await call('xlsx.redo')
    expect([await shown(call, 8), await shown(call, 8, 1)]).toEqual(after)
    expect([...again.earlier!, again].map((x) => (x.relocated as { at: number }).at)).toEqual([6, 4, 2])
    expect(again.history).toEqual({ undo: 2, redo: 1 })
    await call('xlsx.redo')
    expect((await shown(call, 2))[1]).toBe('50')
  })

  test('the file is the one of the same operations made one by one, on every sheet; after Undo it is the one from before', async () => {
    const cells = Array.from({ length: 8 }, (_, i) => [i + 1, { f: `A${i + 1}*2+T!A1`, v: (i + 1) * 2 + 36 }])
    const src = () => book({ sheets: [{ name: 'S', rows: rows(cells) }, { name: 'T', rows: rows([[{ f: 'SUM(S!A1:A8)', v: 36 }, { f: 'S!A4', v: 4 }, { f: 'S!A5&"-"&COUNT(S!B:B)', v: '5-8' }]]) }] })
    const [one, each, none] = [await openBook(await src()), await openBook(await src()), await openBook(await src())]
    await callOf(one)('xlsx.sheetOps', 0, BLOCKS)
    for (const op of BLOCKS) await callOf(each)('xlsx.sheetOp', 0, op)
    const xml = async (o: typeof one) => {
      const saved = await o.save()
      return [await saved.text('xl/worksheets/sheet1.xml'), await saved.text('xl/worksheets/sheet2.xml')]
    }
    const after = await xml(one)
    expect(after).toEqual(await xml(each))
    // (1 + 2 + 4 + 6 + 8; the cell that read A5 now reads A4)
    expect(after[1]).toContain('<v>21</v>')
    await callOf(one)('xlsx.undo')
    for (const o of [one, none]) for (const sheet of [0, 1]) await callOf(o)('xlsx.load', sheet)
    const all = async (o: typeof one) => JSON.stringify([(await callOf(o)('xlsx.block', 0, 0, 9)).rows, (await callOf(o)('xlsx.block', 1, 0, 9)).rows])
    expect(await all(one)).toBe(await all(none))
    expect(await all(await openBook((await one.save()).blob).then(async (o) => (await callOf(o)('xlsx.load', 1), o)))).toBe(await all(none))
    await callOf(one)('xlsx.redo')
    expect(await xml(one)).toEqual(after)
  })

  test('where one is refused none is made, and what could be redone still can', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: '<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="5"><c r="A5"><f t="array" ref="A5:A6">A1:A2</f><v>1</v></c></row><row r="6"><c r="A6"><v>2</v></c></row><row r="8"><c r="A8"><v>8</v></c></row>' }] }))
    const call = callOf(o)
    await call('xlsx.set', 0, [{ r: 0, c: 3, input: 'x' }])
    await call('xlsx.undo')
    const start = await shown(call, 8)
    // (row 6 is a part of the array of A5:A6)
    await expect(call('xlsx.sheetOps', 0, [del(7), del(5)])).rejects.toThrow()
    expect(await shown(call, 8)).toEqual(start)
    expect((await call('xlsx.redo')).history).toEqual({ undo: 1, redo: 0 })
    expect((await shown(call, 1, 3))[0]).toBe('x')
    await expect(call('xlsx.sheetOps', 0, Array.from({ length: 101 }, () => del(7)))).rejects.toThrow('100')
    expect(await call('xlsx.sheetOps', 0, [])).toBeNull()
  })

  test('the oldest steps go as a whole: no Undo gives back only some of the rows', async () => {
    const call = callOf(await openBook(await list(120)))
    await call('xlsx.sheetOps', 0, Array.from({ length: 50 }, (_, i) => del(100 - 2 * i)))
    const after = await shown(call, 120)
    for (let i = 0; i < 151; i++) await call('xlsx.set', 0, [{ r: 0, c: 5, input: String(i) }])
    let n = 0
    while (await call('xlsx.undo')) n++
    expect(n).toBe(151)
    expect(await shown(call, 120)).toEqual(after)
  }, 30_000)

  test('refused with a full history, no older step of Undo is lost; made, the oldest go', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: '<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="5"><c r="A5"><f t="array" ref="A5:A6">A1:A2</f><v>1</v></c></row><row r="6"><c r="A6"><v>2</v></c></row><row r="8"><c r="A8"><v>8</v></c></row>' }] }))
    const call = callOf(o)
    for (let i = 0; i < 200; i++) await call('xlsx.set', 0, [{ r: 0, c: 3, input: String(i) }])
    await call('xlsx.undo')
    const start = [await shown(call, 12), await shown(call, 12, 3)]
    const history = () => call('xlsx.undo').then(() => call('xlsx.redo')).then((x) => x.history)
    expect(await history()).toEqual({ undo: 199, redo: 1 })
    await call('xlsx.redo')
    // (row 6 is a part of the array of A5:A6)
    for (const ops of [[del(9), del(8), del(7), del(5)], [...Array.from({ length: 99 }, () => del(9)), del(5)]]) await expect(call('xlsx.sheetOps', 0, ops)).rejects.toThrow()
    // (cells cut are cleared before their paste, which the array refuses)
    const clip = await call('xlsx.copy', 0, { r0: 0, c0: 0, r1: 0, c1: 0 }, true)
    const paste = { op: 'paste', range: { r0: 5, c0: 0, r1: 5, c1: 0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true, clears: true }
    await expect(call('xlsx.sheetOp', 0, paste)).rejects.toThrow()
    expect(await history()).toEqual({ undo: 200, redo: 0 })
    await call('xlsx.undo')
    expect([await shown(call, 12), await shown(call, 12, 3)]).toEqual(start)
    await call('xlsx.redo')
    expect((await call('xlsx.sheetOps', 0, [del(9), del(8), del(7)])).history).toEqual({ undo: 198, redo: 0 })
  }, 30_000)

  test('cells cut and pasted among them go with them', async () => {
    const o = await openBook(await list(8))
    const call = callOf(o)
    const clip = await call('xlsx.copy', 0, { r0: 0, c0: 0, r1: 0, c1: 0 }, true)
    const start = [await shown(call, 8), await shown(call, 8, 3)]
    const paste = { op: 'paste', range: { r0: 0, c0: 3, r1: 0, c1: 3 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true, clears: true }
    const res = await call('xlsx.sheetOps', 0, [del(6), paste, del(4)])
    expect(res.history).toEqual({ undo: 1, redo: 0 })
    const after = [await shown(call, 8), await shown(call, 8, 3)]
    expect([after[0].join(), after[1][0]]).toEqual([',2,3,4,6,8,,', '1'])
    await call('xlsx.undo')
    expect([await shown(call, 8), await shown(call, 8, 3)]).toEqual(start)
    await call('xlsx.redo')
    expect([await shown(call, 8), await shown(call, 8, 3)]).toEqual(after)
  })
})

describe('in a room', () => {
  const room = async (src: Blob) => {
    const hub = new CollabHub()
    const join = async (name: string, late: number) => {
      const client = await DocumentClient.open(src, { worker: false })
      await client.call('xlsx.load', 0)
      return { client, call: ((m: string, ...args: unknown[]) => (client.call as any)(m, ...args)) as Call, collab: startCollab(client, { transport: new MemoryTransport(hub, () => late), room: 'r', user: { name } }) }
    }
    // (Ann's messages take their time: what Bob does at the same moment is ordered first)
    const [a, b] = [await join('Ann', 40), await join('Bob', 0)]
    const settled = async () => {
      for (let i = 0; i < 500; i++) {
        await new Promise((r) => setTimeout(r, 10))
        if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
      }
      throw new Error('not settled')
    }
    await settled()
    return { a, b, settled, close: () => [a, b].forEach((x) => (x.collab.close(), x.client.destroy())) }
  }

  test('the date and its format are one operation: the same for all, and one Undo', async () => {
    const { a, b, settled, close } = await room(await stamped())
    await a.call('xlsx.set', 0, [{ r: 0, c: 0, ...DAY }, { r: 1, c: 0, ...TIME }, { r: 2, c: 0, ...DAY }])
    await settled()
    for (const x of [a, b]) expect(await shown(x.call, 3)).toEqual(['2026-12-28', '18:00', '2026-12-28'])
    await a.call('xlsx.set', 0, [{ r: 0, c: 0, ...TIME }])
    // (an edit of somebody else in between)
    await b.call('xlsx.set', 0, [{ r: 4, c: 0, input: 'Bob' }])
    await settled()
    await a.call('xlsx.undo')
    await settled()
    for (const x of [a, b]) expect(await shown(x.call, 5)).toEqual(['2026-12-28', '18:00', '2026-12-28', '', 'Bob'])
    await a.call('xlsx.undo')
    await settled()
    for (const x of [a, b]) expect(await shown(x.call, 5)).toEqual(['5', '05/01/1900', '', '', 'Bob'])
    await a.call('xlsx.redo')
    await settled()
    for (const x of [a, b]) expect(await shown(x.call, 5)).toEqual(['2026-12-28', '18:00', '2026-12-28', '', 'Bob'])
    close()
  }, 30_000)

  test('rows somebody puts in above meanwhile: the rows meant are deleted', async () => {
    const { a, b, settled, close } = await room(await list(8))
    // (what the view of Ann hears, in its order: Bob's row, two of hers, and the answer)
    const told: string[] = []
    a.client.on('collab:xlsx', (res) => res.relocated?.kind === 'shift' && told.push(`${res.remote ? 'Bob' : 'Ann'} ${res.relocated.n} at ${res.relocated.at}`))
    const [res] = await Promise.all([a.call('xlsx.sheetOps', 0, BLOCKS), b.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 })])
    told.push(`answer ${res.relocated.n} at ${res.relocated.at}`)
    await settled()
    for (const x of [a, b]) expect(await shown(x.call, 8)).toEqual(['', '1', '2', '4', '6', '8', '', ''])
    expect(told).toEqual(['Bob 1 at 0', 'Ann -1 at 7', 'Ann -1 at 5', 'answer -1 at 3'])
    close()
  }, 30_000)

  test('one that is refused: none is sent', async () => {
    const { a, b, settled, close } = await room(await book({ sheets: [{ name: 'S', rows: '<row r="1"><c r="A1"><v>1</v></c></row><row r="5"><c r="A5"><f t="array" ref="A5:A6">A1:A2</f><v>1</v></c></row><row r="6"><c r="A6"><v>2</v></c></row><row r="8"><c r="A8"><v>8</v></c></row>' }] }))
    const start = await shown(a.call, 8)
    await expect(a.call('xlsx.sheetOps', 0, [del(7), del(5)])).rejects.toThrow()
    await settled()
    for (const x of [a, b]) expect(await shown(x.call, 8)).toEqual(start)
    close()
  }, 30_000)
})

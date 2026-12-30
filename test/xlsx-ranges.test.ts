/** #411: a selection of several ranges: what the commands on it do to the workbook, alone and in a room */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { getLocalHistory, getPeers, publishLocal } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { bandsOf, overlaps, without } from '../src/core/xlsx/areas'
import { MAX_COL, MAX_ROWS } from '../src/core/xlsx/limits'
import type { Range, SheetOp } from '../src/core/xlsx/types'
import { addArea, addsRange, areasOf, inPlace, ofAreas, peerRanges, takeOut, withoutDeleted, type Area } from '../src/react/xlsx/selection'
import { at, book, openBook, rows } from './xlsx-builder'

const g = (a: string, b = a): Range => ({ r0: at(a).r, c0: at(a).c, r1: at(b).r, c1: at(b).c })
const grid = () => book({ sheets: [{ name: 'S', rows: rows([[1, 2, 3, 4], [5, 6, 7, 8], [9, 10, 11, 12], [13, 14, 15, 16]]) }] })

/** a range widened by the merged cells it touches, as the view widens every selected range of cells */
const withMerges = (r: Range, merges: Range[]): Range => {
  const m = merges.find((m) => overlaps(m, r) && (m.r0 < r.r0 || m.c0 < r.c0 || m.r1 > r.r1 || m.c1 > r.c1))
  return m ? withMerges({ r0: Math.min(r.r0, m.r0), c0: Math.min(r.c0, m.c0), r1: Math.max(r.r1, m.r1), c1: Math.max(r.c1, m.c1) }, merges) : r
}
const rect = (a: Area): Range => ({ r0: Math.min(a.ar, a.fr), c0: Math.min(a.ac, a.fc), r1: Math.max(a.ar, a.fr), c1: Math.max(a.ac, a.fc) })
const one = (ref: string): Area => ({ ar: at(ref).r, ac: at(ref).c, fr: at(ref).r, fc: at(ref).c })

describe('ranges', () => {
  test('what is left of a range beside another', () => {
    expect(without(g('A1', 'C3'), g('B2'))).toEqual([g('A1', 'C1'), g('A2'), g('C2'), g('A3', 'C3')])
    expect(without(g('A1', 'B2'), g('D4'))).toEqual([g('A1', 'B2')])
    expect(without(g('B2'), g('A1', 'C3'))).toEqual([])
  })

  test('their cells, each once', () => {
    const cells = bandsOf([g('A1', 'B2'), g('B2', 'C3'), g('A1')]).reduce((n, b) => n + (b.r1 - b.r0 + 1) * b.cols.reduce((w, [a, z]) => w + z - a + 1, 0), 0)
    expect(cells).toBe(7)
  })

  test('a selection keeps the order its ranges were made in, and which is the current one', () => {
    const sel = addArea(addArea(one('A1'), one('B2')), one('C3'))
    expect(areasOf(sel)).toEqual([one('A1'), one('B2'), one('C3')])
    const middle = ofAreas(areasOf(sel), 1)
    expect([middle.ar, middle.at]).toEqual([1, 1])
    expect(areasOf(inPlace(middle, one('D4')))).toEqual([one('A1'), one('D4'), one('C3')])
    // one range is the object it always was
    expect(ofAreas([one('A1')])).toEqual(one('A1'))
  })

  test('whole columns are cut by whole ones only: a cell of them is not taken out', () => {
    const cols: Area = { ar: 0, ac: 1, fr: 9, fc: 3, whole: 'col' }
    const of = () => ({ r0: 0, c0: 1, r1: MAX_ROWS - 1, c1: 3 })
    expect(takeOut([cols], of, g('C3'), 10, 5, [])).toBeUndefined()
    // nothing is taken of the others either: the click does nothing
    expect(takeOut([one('C3'), cols], (a) => (a.whole ? of() : g('C3')), g('C3'), 10, 5, [])).toBeUndefined()
    expect(takeOut([cols], of, { r0: 0, c0: 2, r1: MAX_ROWS - 1, c1: 2 }, 10, 5, [])).toEqual([
      { ar: 0, ac: 1, fr: 9, fc: 1, whole: 'col' },
      { ar: 0, ac: 3, fr: 9, fc: 3, whole: 'col' },
    ])
    const sheet: Area = { ar: 0, ac: 0, fr: 9, fc: 4, whole: 'all' }
    expect(takeOut([sheet], () => ({ r0: 0, c0: 0, r1: MAX_ROWS - 1, c1: MAX_COL }), g('C3'), 10, 5, [])).toBeUndefined()
  })

  test('columns taken out by their headings leave selected rows as they are, and rows the columns', () => {
    const col: Area = { ar: 0, ac: 1, fr: 9, fc: 1, whole: 'col' }
    const row: Area = { ar: 4, ac: 0, fr: 4, fc: 4, whole: 'row' }
    const colB = { r0: 0, c0: 1, r1: MAX_ROWS - 1, c1: 1 }
    const row5 = { r0: 4, c0: 0, r1: 4, c1: MAX_COL }
    const of = (a: Area) => (a.whole === 'col' ? colB : a.whole === 'row' ? row5 : rect(a))
    expect(takeOut([col, row], of, colB, 10, 5, [])).toEqual([row])
    expect(takeOut([col, row], of, row5, 10, 5, [])).toEqual([col])
    // cells the column goes through are taken out with it
    expect(takeOut([col, row, one('B2')], of, colB, 10, 5, [])).toEqual([row])
    // a cell is taken out of neither
    expect(takeOut([col, row], of, g('B5'), 10, 5, [])).toBeUndefined()
  })

  test('a cell taken out does not come back through a merged cell', () => {
    // merged A2:A3 beside what is taken: A1:C3 without C3
    const merges = [g('A2', 'A3')]
    const area: Area = { ar: 0, ac: 0, fr: 2, fc: 2 }
    const left = takeOut([area], () => g('A1', 'C3'), g('C3'), 10, 5, merges)!
    for (const a of left) expect(overlaps(withMerges(rect(a), merges), g('C3'))).toBe(false)
  })

  test('random merged cells and clicks: the pieces, widened, are the range without what was taken', () => {
    let seed = 7
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    const cellsOf = (list: Range[]) => {
      const out = new Set<string>()
      for (const x of list) for (let r = x.r0; r <= x.r1; r++) for (let c = x.c0; c <= x.c1; c++) out.add(`${r},${c}`)
      return [...out].sort()
    }
    for (let run = 0; run < 1500; run++) {
      const merges: Range[] = []
      for (let i = 0; i < 14; i++) {
        const [r0, c0] = [rnd(7), rnd(7)]
        const m = { r0, c0, r1: r0 + rnd(3), c1: c0 + rnd(3) }
        if ((m.r1 > m.r0 || m.c1 > m.c0) && !merges.some((o) => overlaps(o, m))) merges.push(m)
      }
      const [r0, c0] = [rnd(5), rnd(5)]
      const had = withMerges({ r0, c0, r1: r0 + rnd(5), c1: c0 + rnd(5) }, merges)
      let list: Area[] = [{ ar: had.r0, ac: had.c0, fr: had.r1, fc: had.c1 }]
      let want = cellsOf([had])
      // one cell after the other
      for (let click = 0; click < 4 && list.length; click++) {
        const [r, c] = want[rnd(want.length)].split(',').map(Number)
        const hole = withMerges({ r0: r, c0: c, r1: r, c1: c }, merges)
        list = takeOut(list, (a) => withMerges(rect(a), merges), hole, 20, 20, merges)!
        const gone = new Set(cellsOf([hole]))
        want = want.filter((x) => !gone.has(x))
        expect(cellsOf(list.map((a) => withMerges(rect(a), merges)))).toEqual(want)
      }
    }
  })

  test('Ctrl adds a range, on a Mac the command key, where Ctrl+click is the menu', () => {
    const keys = (ctrlKey: boolean, metaKey: boolean, shiftKey = false) => ({ ctrlKey, metaKey, shiftKey })
    expect([addsRange(keys(true, false), true), addsRange(keys(false, true), true)]).toEqual([false, true])
    expect([addsRange(keys(true, false), false), addsRange(keys(false, true), false), addsRange(keys(false, false), false)]).toEqual([true, true, false])
    expect(addsRange(keys(true, true, true), false)).toBe(false)
  })

  test('what a peer says is selected is checked: a list too long, fields that are no cells, no list', () => {
    const own = g('A1')
    for (const said of [undefined, null, 'A1', 7, {}, [], [null], [{ r0: -1, c0: 0, r1: 0, c1: 0 }], [{ r0: 1, c0: 0, r1: 0, c1: 0 }], [{ r0: '0', c0: 0, r1: 0, c1: 0 }], [{ r0: 0, c0: 0, r1: Infinity, c1: 0 }]])
      expect(peerRanges(said, own, 100)).toEqual([own])
    expect(peerRanges([g('B2'), 'x', g('C3')], own, 100)).toEqual([g('B2'), g('C3')])
    expect(peerRanges(Array.from({ length: 1_000_000 }, () => g('B2')), own, 100)).toHaveLength(100)
  })

  test('a range whose rows were all deleted goes from the list', () => {
    const s = ofAreas([one('A2'), { ar: 4, ac: 0, fr: 5, fc: 1 }, one('C9')], 1)
    expect(withoutDeleted(s, 'row', 1, 1)).toEqual(ofAreas([{ ar: 4, ac: 0, fr: 5, fc: 1 }, one('C9')], 0))
    // the current one deleted: another has the active cell
    expect(withoutDeleted(s, 'row', 4, 2)).toEqual(ofAreas([one('A2'), one('C9')], 1))
    // some of its rows: it stays
    expect(withoutDeleted(s, 'row', 5, 1)).toBe(s)
    // all of them: the current one stays, as a single range does
    expect(withoutDeleted(s, 'row', 0, 20)).toEqual({ ar: 4, ac: 0, fr: 5, fc: 1 })
    // whole columns keep their rows
    const cols = ofAreas([{ ar: 0, ac: 2, fr: 9, fc: 2, whole: 'col' }, one('A2')])
    expect(withoutDeleted(cols, 'row', 0, 20)).toEqual({ ar: 0, ac: 2, fr: 9, fc: 2, whole: 'col' })
  })
})

type Call = (method: string, ...args: unknown[]) => Promise<any>
const value = async (call: Call, ref: string) => (await call('xlsx.cell', 0, at(ref).r, at(ref).c))?.value ?? ''
const css = async (call: Call, ref: string) => {
  const { rows } = await call('xlsx.block', 0, 0, 8)
  const cell = rows.find((x: any) => x.r === at(ref).r)?.cells.find((x: any) => x[0] === at(ref).c)
  return cell?.[2] ?? 0
}
const RANGES = [g('A1', 'B2'), g('D4'), g('A4')]
const clears = (): SheetOp[] => RANGES.map((range) => ({ op: 'clear', range }))

describe('one command on several ranges', () => {
  test('alone: a format is one step of Undo, each range has an outline of its own', async () => {
    const o = await openBook(await grid())
    const call: Call = (m, ...a) => o.engine.call(m as never, a as never)
    const res = await call('xlsx.format', 0, RANGES, { border: 'outer' })
    expect(res.history).toEqual({ undo: 1, redo: 0 })
    expect(res.earlier.length).toBe(2)
    for (const ref of ['A1', 'B2', 'D4', 'A4']) expect(await css(call, ref)).not.toBe(0)
    expect(await css(call, 'C3')).toBe(0)
    await call('xlsx.undo')
    for (const ref of ['A1', 'B2', 'D4', 'A4']) expect(await css(call, ref)).toBe(0)
  })

  test('figures count a cell of two ranges once', async () => {
    const o = await openBook(await grid())
    const call: Call = (m, ...a) => o.engine.call(m as never, a as never)
    const stats = await call('xlsx.stats', 0, [g('A1', 'B2'), g('B2', 'C2'), g('D4')])
    // 1 + 2 + 5 + 6 + 7 + 16
    expect([stats.count, stats.sum]).toEqual([6, 37])
  })

  test('a list of addresses, and a name of several areas, name all of them', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]) }, { name: 'T, 2', rows: rows([[1]]) }], names: `<definedName name="Two">S!$B$2,S!$D$4:$E$5</definedName>` }))
    const call: Call = (m, ...a) => o.engine.call(m as never, a as never)
    const place = (text: string) => call('xlsx.placeOf', 0, text, at('A1'))
    expect(await place('A1:B2,D4')).toEqual({ sheet: 0, ...g('A1', 'B2'), more: [g('D4')] })
    expect(await place("'T, 2'!A1, 'T, 2'!C3")).toEqual({ sheet: 1, ...g('A1'), more: [g('C3')] })
    expect(await place('two')).toEqual({ sheet: 0, ...g('B2'), more: [g('D4', 'E5')] })
    expect(await place('A1,nothing')).toBeUndefined()
  })

  type Copy = { client: DocumentClient; collab: Collab }
  const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
  async function room(src: Blob): Promise<[Copy, Copy]> {
    const hub = new CollabHub()
    const join = async (name: string) => {
      const client = await DocumentClient.open(src, { worker: false })
      const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'x', user: { name } })
      for (let i = 0; i < 1000 && collab.status !== 'live'; i++) await sleep(2)
      await client.call('xlsx.load', 0)
      return { client, collab }
    }
    return [await join('a'), await join('b')]
  }
  const settle = async (copies: Copy[]) => {
    for (let i = 0; i < 2000; i++) {
      await sleep(2)
      await Promise.all(copies.map((c) => c.collab.session.idle()))
      if (copies.every((c) => c.collab.pending === 0) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  const callOf = (c: Copy): Call => (m, ...a) => (c.client.call as any).call(c.client, m, ...a) as Promise<any>
  const values = async (c: Copy) => (await Promise.all(['A1', 'B2', 'D4', 'A4', 'C3'].map((ref) => value(callOf(c), ref)))).join('|')

  test('in a room: clears and formats are one step of Undo each, the same for all', async () => {
    const [a, b] = await room(await grid())
    await callOf(a)('xlsx.sheetOps', 0, clears(), true)
    await callOf(a)('xlsx.format', 0, RANGES, { b: true })
    await settle([a, b])
    expect(await values(b)).toBe('||||11')
    expect(getLocalHistory(a.client)).toEqual({ undo: 2, redo: 0 })
    await callOf(a)('xlsx.undo')
    await callOf(a)('xlsx.undo')
    await settle([a, b])
    for (const c of [a, b]) {
      expect(await values(c)).toBe('1|6|16|13|11')
      for (const ref of ['A1', 'B2', 'D4', 'A4']) expect(await css(callOf(c), ref)).toBe(0)
    }
    expect(getLocalHistory(a.client)).toEqual({ undo: 0, redo: 2 })
    await callOf(a)('xlsx.redo')
    await settle([a, b])
    expect(await values(b)).toBe('||||11')
  })

  test('in a room: one that a protected sheet refuses refuses them all', async () => {
    const src = await book({ sheets: [{ name: 'S', rows: rows([[1, 2], [3, 4]]), tail: '<sheetProtection sheet="1"/>' }] })
    const [a, b] = await room(src)
    await expect(callOf(a)('xlsx.sheetOps', 0, [{ op: 'clear', range: g('A1') }, { op: 'clear', range: g('B2') }], true)).rejects.toThrow()
    await expect(callOf(a)('xlsx.format', 0, [g('A1'), g('B2')], { b: true })).rejects.toThrow()
    await settle([a, b])
    expect(await value(callOf(b), 'A1')).toBe('1')
    expect(getLocalHistory(a.client)).toEqual({ undo: 0, redo: 0 })
  })

  test('in a room: the others are told of every range, the current one as before', async () => {
    const [a, b] = await room(await grid())
    publishLocal(a.client, { sheet: 0, range: g('D4'), ar: 3, ac: 3, ranges: [g('A1', 'B2'), g('D4')] })
    for (let i = 0; i < 500 && !(getPeers(b.client)[0]?.presence as any)?.ranges; i++) await sleep(2)
    expect(getPeers(b.client)[0]!.presence).toMatchObject({ k: 'xlsx', range: g('D4'), ranges: [g('A1', 'B2'), g('D4')] })
  })

  test('in a room: part of an array formula in one range refuses the command for all of them, on both', async () => {
    const src = await book({ sheets: [{ name: 'S', rows: '<row r="1"><c r="A1"><v>1</v></c><c r="C1"><f t="array" ref="C1:C2">A1*2</f><v>2</v></c></row><row r="2"><c r="C2"><v>2</v></c></row>' }] })
    const [a, b] = await room(src)
    await expect(callOf(a)('xlsx.sheetOps', 0, [{ op: 'clear', range: g('A1') }, { op: 'clear', range: g('C2') }], true)).rejects.toThrow()
    await settle([a, b])
    for (const c of [a, b]) expect(await value(callOf(c), 'A1')).toBe('1')
    expect(getLocalHistory(a.client)).toEqual({ undo: 0, redo: 0 })
  })
})

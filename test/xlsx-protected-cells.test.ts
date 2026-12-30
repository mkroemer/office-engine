/** A protected sheet: which cells can be typed in (Tab goes from one to the next), and what a hidden cell holds (#419) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { movedCells } from '../src/core/xlsx/clip'
import { Engine } from '../src/core/worker/engine'
import type { UnlockedRows, XlsxClip } from '../src/core/xlsx/types'
import { isUnlocked, nextUnlocked, type Form } from '../src/react/xlsx/unlocked'
import { book, openBook, rows, type Opened } from './xlsx-builder'

// styles: 1 unlocked, 2 hidden (and locked), 3 hidden and unlocked
const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="4"><xf/><xf applyProtection="1"><protection locked="0"/></xf><xf applyProtection="1"><protection hidden="1"/></xf><xf applyProtection="1"><protection locked="0" hidden="1"/></xf></cellXfs></styleSheet>'
const PROTECT = '<sheetProtection sheet="1"/>'
const FORM = rows([
  ['Item', 'Price', 'Total'],
  ['Pen', { s: 1, v: 3 }, { f: 'B2*1234', v: 3702, s: 2 }],
  ['Ink', { s: 1, v: 5 }, { f: 'B3*2', v: 10, s: 3 }],
])
const make = (o: { rows?: string; tail?: string; head?: string } = {}) => book({ styles: STYLES, sheets: [{ name: 'S', rows: o.rows ?? FORM, head: o.head, tail: o.tail ?? PROTECT }, { name: 'T', rows: '' }] })
const cell = (o: Opened, r: number, c: number) => o.engine.call('xlsx.cell', [0, r, c]) as Promise<any>
const unlocked = (o: Opened) => o.engine.call('xlsx.unlocked', [0]) as Promise<UnlockedRows[] | undefined>
const FROM = { r0: 1, c0: 2, r1: 2, c1: 2 }

describe('a hidden formula', () => {
  test('is not told, as long as the sheet is protected', async () => {
    const o = await openBook(await make())
    expect(await cell(o, 1, 2)).toEqual({ value: '', type: 'number', hidden: true, formula: undefined })
    expect((await cell(o, 1, 1)).value).toBe('3')
    expect(await o.shown(0, 1, 2)).toBe('3702')
    const open = await openBook(await make({ tail: '' }))
    expect(await cell(open, 1, 2)).toMatchObject({ formula: '=B2*1234' })
    expect((await cell(open, 1, 2)).hidden).toBeUndefined()
  })

  test('is not found, not replaced in, and is copied as its value, also when it is cut; filled it is a formula', async () => {
    const o = await openBook(await make())
    expect(await o.engine.call('xlsx.find', [0, '1234', { formulas: true }])).toEqual([])
    expect(await o.engine.call('xlsx.find', [0, '3702', { formulas: true }])).toMatchObject([{ r: 1, c: 2 }])
    expect(await o.engine.call('xlsx.replace', [0, '2', '9', { formulas: true }])).toBeNull()
    const copy = async (...more: unknown[]) => ((await o.engine.call('xlsx.copy', [0, FROM, ...more] as never)) as any).cells.map((r: any[]) => r[0][3] ?? r[0][1])
    expect(await copy()).toEqual([3702, 10])
    expect(await copy(true)).toEqual([3702, 10])
    // (for the move alone, and not of the locked cell, which cannot be moved)
    const cut: any = await o.engine.call('xlsx.copy', [0, FROM, true])
    expect(cut.hidden).toEqual([[1, 0, [cut.cells[1][0][0], 10, 3, 'B3*2']]])
    expect(await copy(false, undefined, true)).toEqual(['B2*1234', 'B3*2'])
    const open = await openBook(await make({ tail: '' }))
    expect(((await open.engine.call('xlsx.copy', [0, FROM])) as any).cells[0][0][3]).toBe('B2*1234')
  })

  test('is not told by a duplicate of the sheet, nor by a cell it was filled into', async () => {
    const o = await openBook(await make())
    await o.engine.call('xlsx.sheetOp', [0, { op: 'fill', range: { r0: 2, c0: 2, r1: 2, c1: 3 }, dir: 'right' }] as never).then(() => expect('locked').toBe('refused'), () => {})
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }] as never)
    await o.load(1)
    expect(await cell(o, 1, 2)).toMatchObject({ hidden: true, value: '' })
    expect((await o.engine.call('xlsx.cell', [1, 1, 2])) as any).toMatchObject({ hidden: true, value: '' })
    expect(await o.engine.call('xlsx.find', [1, '1234', { formulas: true }])).toEqual([])
    const free = await openBook(await make({ rows: rows([[{ s: 3, f: 'B1*2', v: 10 }, { s: 1, v: 5 }], [{ s: 1 }]]) }))
    await free.engine.call('xlsx.sheetOp', [0, { op: 'fill', range: { r0: 0, c0: 0, r1: 1, c1: 0 }, dir: 'down' }] as never)
    expect(await cell(free, 1, 0)).toMatchObject({ hidden: true, value: '' })
    expect(await (await free.save()).text('xl/worksheets/sheet1.xml')).toContain('B2*2')
  })

  const move = async (call: (m: 'xlsx.copy' | 'xlsx.sheetOp', args: any) => Promise<any>, to: number, r: number, c: number) => {
    const clip: XlsxClip = await call('xlsx.copy', [0, { r0: 2, c0: 2, r1: 2, c1: 2 }, true])
    await call('xlsx.sheetOp', [to, { op: 'paste', range: { r0: r, c0: c, r1: r, c1: c }, cells: movedCells(clip), from: { sheet: clip.sheet, r0: 2, c0: 2 }, moved: true, clears: true }])
  }

  test('moved within the sheet is the formula still, and is not told; on a sheet that is not protected it is its value', async () => {
    const o = await openBook(await make())
    await o.load(1)
    const call = (m: 'xlsx.copy' | 'xlsx.sheetOp', args: any) => o.engine.call(m, args)
    await move(call, 0, 1, 1)
    expect(await o.shown(0, 1, 1)).toBe('10')
    expect(await cell(o, 1, 1)).toMatchObject({ hidden: true, value: '' })
    expect(await (await o.save()).text('xl/worksheets/sheet1.xml')).toContain('<f>B3*2</f>')
    await o.engine.call('xlsx.undo', [])
    await move(call, 1, 4, 4)
    const there = async () => [await o.shown(0, 2, 2), await o.shown(1, 4, 4), await o.formula(1, 4, 4)]
    expect(await there()).toEqual(['', '10', undefined])
    const saved = await o.save()
    expect((await saved.text('xl/worksheets/sheet1.xml')) + (await saved.text('xl/worksheets/sheet2.xml'))).not.toContain('B3*2')
    await o.engine.call('xlsx.undo', [])
    expect(await there()).toEqual(['10', '', undefined])
    expect(await (await o.save()).text('xl/worksheets/sheet1.xml')).toContain('B3*2')
    await o.engine.call('xlsx.redo', [])
    expect(await there()).toEqual(['', '10', undefined])
  })

  test('moved to an open sheet in a shared room is its value in every copy', async () => {
    const hub = new CollabHub()
    const file = await make()
    const join = async (name: string) => {
      const client = await DocumentClient.open(file, { worker: false })
      await client.call('xlsx.load', 0)
      await client.call('xlsx.load', 1)
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 5), room: 'form', user: { name } }) }
    }
    const all = [await join('Ann'), await join('Bo')]
    await new Promise((r) => setTimeout(r, 100))
    await move((m, args) => all[0].client.call(m, ...(args as [any, any])), 1, 4, 4)
    for (let i = 0; i < 300 && !all.every((x) => x.collab.pending === 0 && x.collab.status === 'live' && x.collab.session.rev > 0); i++) await new Promise((r) => setTimeout(r, 10))
    await Promise.all(all.map((x) => x.collab.session.idle()))
    for (const { client } of all) {
      const o = await openBook((await client.call('save')) as Blob)
      await o.load(1)
      expect([await o.shown(0, 2, 2), await o.shown(1, 4, 4), await o.formula(1, 4, 4)]).toEqual(['', '10', undefined])
    }
  })

  test('is not told, nor found, while the sheet is read: whether it is protected comes after the rows', async () => {
    const many = (tail: string) => make({ tail, rows: FORM + Array.from({ length: 40_000 }, (_, i) => `<row r="${i + 4}"><c r="A${i + 4}"><v>${i}</v></c><c r="B${i + 4}"><v>1</v></c></row>`).join('') })
    for (const tail of [PROTECT, '']) {
      const early: any[] = []
      let read = false
      const engine: Engine = new Engine((event, data: any) => {
        read ||= event === 'xlsx:progress' && data.done
        if (event !== 'xlsx:progress' || data.done || data.rows < 5 || early.length) return
        early.push(engine.call('xlsx.cell', [0, 1, 2]), engine.call('xlsx.find', [0, '1234', { formulas: true }]), engine.call('xlsx.find', [0, '3702', { formulas: true }]))
      })
      await engine.open(await many(tail), {})
      await engine.call('xlsx.load', [0])
      while (!read) await new Promise((r) => setTimeout(r, 5))
      expect(early.length).toBe(3)
      expect(await early[0]).toMatchObject({ hidden: true, value: '', formula: undefined })
      expect(await early[1]).toEqual([])
      expect(await early[2]).toHaveLength(1)
      expect(((await engine.call('xlsx.cell', [0, 1, 2])) as any).formula).toBe(tail ? undefined : '=B2*1234')
    }
  })

  test('is #N/A for FORMULATEXT, and computes as before', async () => {
    const o = await openBook(await make())
    await o.load(1)
    await o.set(1, 'A1', '=FORMULATEXT(S!C2)')
    await o.set(1, 'A2', '=S!C2')
    await o.set(1, 'A3', '=ISFORMULA(S!C2)')
    expect([await o.shown(1, 0, 0), await o.shown(1, 1, 0), await o.shown(1, 2, 0)]).toEqual(['#N/A', '3702', 'TRUE'])
    await o.set(0, 'B2', '4')
    expect(await o.shown(0, 1, 2)).toBe('4936')
    expect(await (await o.save()).text('xl/worksheets/sheet1.xml')).toContain('B2*1234')
  })
})

describe('the unlocked cells', () => {
  test('of cells, columns and rows; none are told of a sheet that is not protected', async () => {
    expect(await unlocked(await openBook(await make()))).toEqual([{ r0: 1, r1: 1, cols: [[1, 1]] }, { r0: 2, r1: 2, cols: [[1, 2]] }])
    expect(await unlocked(await openBook(await make({ tail: '' })))).toBeUndefined()
    const o = await openBook(await make({ head: '<cols><col min="2" max="3" width="9" style="1"/></cols>', rows: rows([['a', 'locked', { s: 1, v: 1 }]]) + '<row r="3" s="1" customFormat="1"><c r="B3"/></row><row r="9" s="1" customFormat="1"/>' }))
    expect(await unlocked(o)).toEqual([
      { r0: 0, r1: 0, cols: [[2, 2]] },
      { r0: 1, r1: 1, cols: [[1, 2]] },
      { r0: 2, r1: 2, cols: [[0, 0], [2, 16383]] },
      { r0: 3, r1: 7, cols: [[1, 2]] },
      { r0: 8, r1: 8, cols: [[0, 16383]] },
      { r0: 9, r1: 1048575, cols: [[1, 2]] },
    ])
  })

  test('are those the sheet takes an entry in, also after one was pasted with its format', async () => {
    const o = await openBook(await make())
    const clip: any = await o.engine.call('xlsx.copy', [0, { r0: 0, c0: 0, r1: 0, c1: 0 }])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'paste', range: { r0: 1, c0: 1, r1: 1, c1: 1 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 } } as never])
    const list = (await unlocked(o))!
    for (let r = 0; r < 4; r++) for (let c = 0; c < 4; c++) {
      const took = await (o.engine.call('xlsx.set', [0, [{ r, c, input: '1' }]]) as Promise<unknown>).then(() => true, () => false)
      expect([r, c, isUnlocked(list, r, c)]).toEqual([r, c, took])
    }
  })
})

describe('Tab', () => {
  const form = (unlocked: UnlockedRows[], more: Partial<Form> & { hidden?: { rows?: number[]; cols?: number[] } } = {}): Form => ({
    unlocked, merges: [], rows: 10, cols: 6,
    rowAxis: { count: 100, size: (i: number) => (more.hidden?.rows?.includes(i) ? 0 : 20) } as Form['rowAxis'],
    colAxis: { count: 26, size: (i: number) => (more.hidden?.cols?.includes(i) ? 0 : 64) } as Form['colAxis'],
    ...more,
  })
  const round = (s: Form, from: [number, number], back = false) => {
    const out: string[] = []
    let at: { r: number; c: number } | undefined = { r: from[0], c: from[1] }
    while (out.length < 12 && (at = nextUnlocked(s, at, back)) && !out.includes('ABCDEFGH'[at.c] + (at.r + 1))) out.push('ABCDEFGH'[at.c] + (at.r + 1))
    return out.join(' ')
  }
  const TWO: UnlockedRows[] = [{ r0: 1, r1: 2, cols: [[1, 1], [3, 4]] }, { r0: 6, r1: 6, cols: [[0, 0]] }]

  test('goes along the unlocked cells and round, back with Shift, from a locked cell too', () => {
    expect(round(form(TWO), [1, 1])).toBe('D2 E2 B3 D3 E3 A7 B2')
    expect(round(form(TWO), [1, 1], true)).toBe('A7 E3 D3 B3 E2 D2 B2')
    expect(round(form(TWO), [4, 3])).toStartWith('A7 B2')
    expect(round(form(TWO), [4, 3], true)).toStartWith('E3 D3')
    expect(round(form(TWO), [8, 0])).toStartWith('B2')
    expect(round(form(TWO), [0, 0], true)).toStartWith('A7')
  })

  test('passes over hidden cells and those under a merged one; stays where nothing else is unlocked', () => {
    expect(round(form(TWO, { hidden: { rows: [2], cols: [3] } }), [1, 1])).toBe('E2 A7 B2')
    expect(round(form(TWO, { merges: [{ r0: 1, c0: 3, r1: 2, c1: 4 }] }), [1, 1])).toBe('D2 B3 A7 B2')
    expect(nextUnlocked(form([{ r0: 1, r1: 1, cols: [[1, 1]] }]), { r: 1, c: 1 }, false)).toBeUndefined()
    expect(nextUnlocked(form([]), { r: 1, c: 1 }, false)).toBeUndefined()
    expect(nextUnlocked({ ...form([]), unlocked: undefined }, { r: 1, c: 1 }, false)).toBeUndefined()
  })

  test('back from the first cell of an unlocked column is its last filled row, not the end of the sheet', () => {
    const s = form([{ r0: 0, r1: 1048575, cols: [[1, 1]] }])
    expect(nextUnlocked(s, { r: 0, c: 1 }, true)).toEqual({ r: 9, c: 1 })
    expect(nextUnlocked(s, { r: 9, c: 1 }, false)).toEqual({ r: 10, c: 1 })
    expect(nextUnlocked(s, { r: 99, c: 1 }, false)).toEqual({ r: 0, c: 1 })
  })

  test('goes to the rows that are unlocked below the last cell too, both ways', () => {
    const s = form([{ r0: 1, r1: 1, cols: [[1, 1]] }, { r0: 140, r1: 140, cols: [[0, 16383]] }])
    expect(nextUnlocked(s, { r: 1, c: 1 }, true)).toEqual({ r: 140, c: 5 })
    expect(nextUnlocked(s, { r: 1, c: 1 }, false)).toEqual({ r: 140, c: 0 })
    // (under it an unlocked column: that goes to the end of the sheet)
    const column = form([{ r0: 0, r1: 139, cols: [[1, 1]] }, { r0: 140, r1: 140, cols: [[0, 16383]] }, { r0: 141, r1: 1048575, cols: [[1, 1]] }])
    expect(nextUnlocked(column, { r: 0, c: 1 }, true)).toEqual({ r: 140, c: 5 })
  })

  test('is quick where the unlocked column is hidden, or merged from top to bottom, with many merged cells', () => {
    const merges = Array.from({ length: 2000 }, (_, i) => ({ r0: i * 400, r1: i * 400 + 399, c0: 1, c1: 2 }))
    const rowAxis = { count: 1048576, size: () => 20 } as Form['rowAxis']
    const list: UnlockedRows[] = [{ r0: 0, r1: 1048575, cols: [[2, 2]] }]
    const t = performance.now()
    expect(nextUnlocked(form(list, { merges, rowAxis }), { r: 5, c: 0 }, false)).toEqual({ r: 800000, c: 2 })
    expect(nextUnlocked(form(list, { merges, rowAxis, hidden: { cols: [2] } }), { r: 5, c: 0 }, false)).toBeUndefined()
    expect(performance.now() - t).toBeLessThan(2000)
  })
})

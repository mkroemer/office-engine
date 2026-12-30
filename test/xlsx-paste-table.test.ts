/** a table pasted from another program: its cells by their values, its formats as content (#620, #362) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { getLocalHistory } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { TOO_LARGE } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { openSource } from '../src/core/source'
import type { PastedSheetCell } from '../src/core/xlsx/types'
import { ZipArchive } from '../src/core/zip'
import { book, openBook, rows, type Opened } from './xlsx-builder'

const TABLE: (PastedSheetCell | null)[][] = [
  [{ text: 'Head', v: 'Head', look: { b: true, fill: '#ffff00', align: 'center' }, span: [1, 2] }, null, { text: 'tall', v: 'tall', link: 'https://example.com/', span: [2, 1] }],
  [{ text: '00123', v: '00123' }, { text: '=1+1', v: '=1+1' }, null],
  [{ text: '1.500.000', v: 1500000 }, { text: '12,5%', v: 0.125 }, { text: '1.500' }],
]
const A3 = { r0: 2, c0: 0, r1: 4, c1: 2 }

const cells = async (b: Opened) => {
  const clip: any = await b.engine.call('xlsx.copy', [0, A3])
  const fresh: any = await openBook((await b.engine.call('save', [])) as Blob)
  const read: any = await fresh.engine.call('xlsx.copy', [0, A3])
  // (the same after saving and opening again)
  const plain = (c: any) => c.cells.flatMap((line: any[], r: number) => line.flatMap((x, col) => (x && x[1] !== '' ? [[r, col, x[0], x[1]]] : [])))
  expect(plain(read)).toEqual(plain(clip))
  return { values: read.cells.map((l: any[]) => l.map((x) => (x ? x[1] : null))), at: (r: number, c: number) => ({ type: read.cells[r][c]?.[0], v: read.cells[r][c]?.[1], format: fresh.info.xlsx.formats[read.cells[r][c]?.[2] ?? 0], css: fresh.info.xlsx.styles[read.cells[r][c]?.[2] ?? 0], link: read.cells[r][c]?.[5]?.link }) }
}
const paste = (b: Opened, table: typeof TABLE, more: object = {}) => b.engine.call('xlsx.pasteTable', [0, { r: 2, c: 0 }, table, more])

describe('xlsx.pasteTable', () => {
  const start = async () => openBook(await book({ sheets: [{ name: 'S', rows: rows([['a']]) }] }))

  test('text stays text, numbers are their values in every locale, and what has no value is read as typed', async () => {
    for (const locale of ['en-US', 'de-DE', 'vi-VN']) {
      const b = await start()
      await paste(b, TABLE, { locale })
      const got = await cells(b)
      expect(got.values[1].slice(0, 2)).toEqual(['00123', '=1+1'])
      expect(got.values[2].slice(0, 2)).toEqual([1500000, 0.125])
      // (`1.500` with nothing beside it: as the reader would type it)
      expect(got.values[2][2]).toBe(locale === 'en-US' ? 1.5 : 1500)
      expect(got.at(1, 1).type).toBe(2)
      expect(got.at(2, 1).format).toBe('0.0%')
    }
  })

  test('looks, merged cells and links come with it, and one Undo takes all of it back', async () => {
    const b = await start()
    const before = await cells(b)
    const res: any = await paste(b, TABLE)
    const got = await cells(b)
    expect(got.at(0, 0).css).toMatchObject({ fontWeight: 700, background: '#ffff00', textAlign: 'center' })
    expect(JSON.stringify(got.at(0, 2).link)).toContain('https://example.com/')
    const xml = async () => (await (await b.save()).text('xl/worksheets/sheet1.xml'))!
    expect(await xml()).toContain('<mergeCell ref="A3:B3"/>')
    expect(await xml()).toContain('<mergeCell ref="C3:C4"/>')
    await b.engine.call('xlsx.undo', [])
    expect((await cells(b)).values.flat().filter((v: unknown) => v != null && v !== '')).toEqual(before.values.flat().filter((v: unknown) => v != null))
    expect(await xml()).not.toContain('mergeCell')
    await b.engine.call('xlsx.redo', [])
    expect((await cells(b)).values).toEqual(got.values)
    expect(await xml()).toContain('<mergeCell ref="C3:C4"/>')
    expect(res).toBeTruthy()
  })

  test('over rows a filter hides it goes to the rows shown, and merges nothing across them', async () => {
    const b = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['a'], ['k'], ['k'], ['x'], ['k'], ['k']]) }] }))
    await b.engine.call('xlsx.sheetOp', [0, { op: 'filter', range: { r0: 0, c0: 0, r1: 5, c1: 0 } }])
    await b.engine.call('xlsx.sheetOp', [0, { op: 'filterBy', col: 0, shown: ['k'] }])
    await paste(b, TABLE)
    const xml = (await (await b.save()).text('xl/worksheets/sheet1.xml'))!
    expect(xml).toContain('<mergeCell ref="A3:B3"/>')
    expect(xml).not.toContain('C3:C')
    const clip: any = await b.engine.call('xlsx.copy', [0, { r0: 0, c0: 0, r1: 7, c1: 2 }, true])
    const col = clip.cells.map((l: any[]) => l[0]?.[1] ?? '')
    // row 4 is filtered out and keeps what it had
    expect(col.slice(2, 6)).toEqual(['Head', 'x', '00123', 1500000])
  })

  test('in a shared session every copy has the same cells, formats and merges', async () => {
    const hub = new CollabHub()
    const blob = await book({ sheets: [{ name: 'S', rows: rows([['a']]) }] })
    const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
    const open = async (name: string) => {
      const client = await DocumentClient.open(blob, { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(30)
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 5), room: 't', user: { name } }) }
    }
    const [a, b] = [await open('Ann'), await open('Bo')]
    const settle = async () => {
      for (let i = 0; i < 300; i++) {
        await sleep(10)
        await Promise.all([a.collab.session.idle(), b.collab.session.idle()])
        if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
      }
      throw new Error('did not settle')
    }
    await settle()
    // (Bo writes a format of their own meanwhile: style indexes are not the same on both sides)
    await Promise.all([
      a.client.call('xlsx.pasteTable', 0, { r: 2, c: 0 }, TABLE, {}),
      b.client.call('xlsx.format', 0, { r0: 8, c0: 0, r1: 8, c1: 0 }, { i: true }),
    ])
    await settle()
    const dump = async (x: typeof a) => {
      const clip = await x.client.call('xlsx.copy', 0, { r0: 0, c0: 0, r1: 9, c1: 2 })
      return JSON.stringify([clip.text, clip.cells.map((l) => l.map((c) => c && [c[0], c[1], x.client.info.xlsx!.formats[c[2]], x.client.info.xlsx!.styles[c[2]], c[5]]))])
    }
    expect(await dump(a)).toBe(await dump(b))
    expect(await dump(a)).toContain('00123')
    await a.client.call('xlsx.undo')
    await settle()
    expect(await dump(a)).toBe(await dump(b))
    expect(await dump(a)).not.toContain('00123')
    // (one step for the one who pasted: the merged cells with the cells)
    expect(await a.client.call('save').then(async (x) => new TextDecoder().decode(await (await ZipArchive.open(await openSource(x as Blob))).bytes('xl/worksheets/sheet1.xml')))).not.toContain('mergeCell')
    await a.client.call('xlsx.redo')
    await settle()
    expect(await dump(a)).toBe(await dump(b))
    const xml = async (x: typeof a) => new TextDecoder().decode(await (await ZipArchive.open(await openSource((await x.client.call('save')) as Blob))).bytes('xl/worksheets/sheet1.xml'))
    for (const x of [a, b]) expect([...(await xml(x)).matchAll(/<mergeCell ref="(\w+:\w+)"/g)].map((m) => m[1]).sort()).toEqual(['A3:B3', 'C3:C4'])
    for (const x of [a, b]) x.collab.close(), x.client.destroy()
  })

  test('it does not go around a filter into what is below the list, as no other paste does', async () => {
    const b = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['h'], ['k'], ['x'], ['k'], ['IMPORTANT']]) }] }))
    await b.engine.call('xlsx.sheetOp', [0, { op: 'filter', range: { r0: 0, c0: 0, r1: 3, c1: 0 } }])
    await b.engine.call('xlsx.sheetOp', [0, { op: 'filterBy', col: 0, shown: ['k'] }])
    const lines = ['n1', 'n2', 'n3'].map((v) => [{ text: v }])
    await expect(b.engine.call('xlsx.pasteTable', [0, { r: 1, c: 0 }, lines, {}])).rejects.toThrow('below the list')
    expect(await Promise.all([1, 2, 3, 4].map((r) => b.shown(0, r, 0)))).toEqual(['k', 'x', 'k', 'IMPORTANT'])
    // (and past the last row of the sheet nothing is cut off)
    await expect(b.engine.call('xlsx.pasteTable', [0, { r: 1048575, c: 0 }, lines, {}])).rejects.toThrow('do not fit')
  })

  test('a text longer than a cell can hold is refused by its cell, and nothing of the table is written', async () => {
    const b = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['a']]) }] }))
    const long = 'x'.repeat(32768)
    for (const cell of [{ text: long, v: long }, { text: long }]) {
      await expect(b.engine.call('xlsx.pasteTable', [0, { r: 2, c: 0 }, [[{ text: 'one' }, cell]], {}])).rejects.toThrow('B3')
      expect(await Promise.all([0, 1].map((c) => b.shown(0, 2, c)))).toEqual(['', ''])
    }
    // (as long as a cell can be, it goes in whole)
    await b.engine.call('xlsx.pasteTable', [0, { r: 2, c: 0 }, [[{ text: 'one' }, { text: long.slice(1), v: long.slice(1) }]], {}])
    expect((await b.shown(0, 2, 1)).length).toBe(32767)
  })

  const MERGED: (PastedSheetCell | null)[][] = [
    [{ text: 'H', span: [1, 2] }, null],
    [{ text: 'x' }, { text: '5', v: 5 }],
  ]
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  /** a sheet with the table A1:B3 */
  const listed = () =>
    book({
      sheets: [{ name: 'S', rows: rows([['a', 'b'], [1, 2], [3, 4]]), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
      types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
        'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="L" displayName="L" ref="A1:B3"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/></tableColumns></table>`,
      },
    })

  test('merged cells that would meet a table, also one that grows by the paste, are left out: the values go in', async () => {
    for (const at of [{ r: 3, c: 0 }, { r: 1, c: 2 }, { r: 1, c: 0 }]) {
      const b = await openBook(await listed())
      await b.engine.call('xlsx.pasteTable', [0, at, MERGED, {}])
      expect([await b.shown(0, at.r, at.c), await b.shown(0, at.r + 1, at.c + 1)]).toEqual(['H', '5'])
      expect((await (await b.save()).text('xl/worksheets/sheet1.xml'))!).not.toContain('<mergeCell ')
    }
  })

  test('on a protected sheet that lets no cells be merged the values go in too', async () => {
    // (the cells of row 3 and 4 are unlocked)
    const open = '<c r="A3" s="1"/><c r="B3" s="1"/>'
    const b = await openBook(
      await book({
        sheets: [{ name: 'S', rows: `<row r="3">${open}</row><row r="4">${open.replace(/3"/g, '4"')}</row>`, tail: '<sheetProtection sheet="1"/>' }],
        styles: `<styleSheet xmlns="${NS}"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf applyProtection="1"><protection locked="0"/></xf></cellXfs></styleSheet>`,
      }),
    )
    await b.engine.call('xlsx.pasteTable', [0, { r: 2, c: 0 }, MERGED, {}])
    expect([await b.shown(0, 2, 0), await b.shown(0, 3, 1)]).toEqual(['H', '5'])
    expect((await (await b.save()).text('xl/worksheets/sheet1.xml'))!).not.toContain('<mergeCell ')
  })

  const room = async (blob: Blob, hub = new CollabHub()) => {
    const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
    const client = await DocumentClient.open(blob, { worker: false })
    await client.call('xlsx.load', 0)
    await sleep(30)
    const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 5), room: 't', user: { name: 'Ann' } })
    const settle = async () => {
      for (let i = 0; i < 300; i++) {
        await sleep(10)
        await collab.session.idle()
        if (collab.pending === 0 && collab.status === 'live') return
      }
      throw new Error('did not settle')
    }
    await settle()
    const values = async () => {
      const clip = await client.call('xlsx.copy', 0, { r0: 0, c0: 0, r1: 6, c1: 3 })
      return clip.cells.flatMap((l, r) => l.flatMap((x, c) => (x && x[1] !== '' ? [`${r},${c}=${x[1]}`] : [])))
    }
    return { client, collab, settle, values, close: () => (collab.close(), client.destroy()) }
  }

  test('in a shared session a table pasted beside a table goes in without an error', async () => {
    const x = await room(await listed())
    await x.client.call('xlsx.pasteTable', 0, { r: 1, c: 2 }, MERGED, {})
    await x.settle()
    expect(await x.values()).toContain('2,3=5')
    x.close()
  })

  test('in a shared session the growth of a table is a step of its own, and merged cells stay one with their paste', async () => {
    const x = await room(await listed())
    const before = await x.values()
    // (the two first columns are taken in by the table, the merged cells are beyond an empty one)
    const table: (PastedSheetCell | null)[][] = [[{ text: 'x' }, { text: 'y' }, null, { text: 'H', span: [1, 2] }, null]]
    await x.client.call('xlsx.pasteTable', 0, { r: 3, c: 0 }, table, {})
    await x.settle()
    const merged = async () => new TextDecoder().decode(await (await ZipArchive.open(await openSource((await x.client.call('save')) as Blob))).bytes('xl/worksheets/sheet1.xml')).includes('<mergeCell ')
    expect(await merged()).toBe(true)
    await x.client.call('xlsx.undo')
    await x.client.call('xlsx.undo')
    await x.settle()
    expect(await x.values()).toEqual(before)
    expect(await merged()).toBe(false)
    await x.client.call('xlsx.redo')
    await x.client.call('xlsx.redo')
    await x.settle()
    expect(await x.values()).toContain('3,3=H')
    expect(await merged()).toBe(true)
    x.close()
  })

  test('operations asked for as one leave nothing behind when a later one is refused only once those before it are made', async () => {
    const x = await room(await book({ sheets: [{ name: 'S', rows: rows([['a', 'b'], [1, 2]]) }] }))
    const before = await x.values()
    const paste: any = { op: 'paste', range: { r0: 3, c0: 0, r1: 3, c1: 0 }, cells: [[[1, 'new', 0]]], from: { sheet: '', r0: 3, c0: 0 } }
    // (the rows cannot be sorted once two of their cells are merged: nothing says so before they are)
    const range = { r0: 0, c0: 0, r1: 1, c1: 1 }
    await expect(x.client.call('xlsx.sheetOps', 0, [paste, { op: 'merge', range: { ...range, r0: 1 } }, { op: 'sort', range, col: 0 }])).rejects.toThrow()
    await x.settle()
    expect(await x.values()).toEqual(before)
    x.close()
  })

  describe('what could be redone still can, where nothing of them is made', () => {
    /** a room in which one edit was undone; `steps`: what there is to undo and to redo */
    const undone = async () => {
      const x = await room(await book({ sheets: [{ name: 'S', rows: rows([['a', 'b'], [1, 2]]) }] }))
      await x.client.call('xlsx.set', 0, [{ r: 5, c: 3, input: 'again' }])
      await x.client.call('xlsx.undo')
      await x.settle()
      return { ...x, before: await x.values(), steps: () => getLocalHistory(x.client) }
    }
    const redone = async (x: Awaited<ReturnType<typeof undone>>) => {
      await x.settle()
      expect([await x.values(), x.steps()]).toEqual([x.before, { undo: 0, redo: 1 }])
      await x.client.call('xlsx.redo')
      await x.settle()
      expect([await x.values(), x.steps()]).toEqual([[...x.before, '5,3=again'], { undo: 1, redo: 0 }])
      x.close()
    }
    /** the last of them is refused once the others are made */
    const range = { r0: 0, c0: 0, r1: 1, c1: 1 }
    const late: any[] = [{ op: 'paste', range: { r0: 3, c0: 0, r1: 3, c1: 0 }, cells: [[[1, 'new', 0]]], from: { sheet: '', r0: 3, c0: 0 } }, { op: 'merge', range: { ...range, r0: 1 } }, { op: 'sort', range, col: 0 }]

    for (const [what, table, most] of [
      ['a pasted table too large for the room, and its merged cells', MERGED, 40],
      ['a pasted table too large for the room, whose merged cells are not', [[{ text: 'long '.repeat(400) }, null], ...MERGED], 1000],
      ['a pasted table without merged cells', [[{ text: 'long '.repeat(400) }]], 1000],
    ] as const)
      test(what, async () => {
        const x = await undone()
        ;(x.collab.session as unknown as { most: number }).most = most
        await expect(x.client.call('xlsx.pasteTable', 0, { r: 2, c: 0 }, table as unknown as (PastedSheetCell | null)[][], {})).rejects.toThrow(TOO_LARGE)
        ;(x.collab.session as unknown as { most: number }).most = 0
        await redone(x)
      })

    test('operations of which a later one is refused only once those before it are made', async () => {
      const x = await undone()
      await expect(x.client.call('xlsx.sheetOps', 0, late)).rejects.toThrow()
      await redone(x)
    })

    test('rows deleted before the one that is refused stay deleted, and no older step is taken back for them', async () => {
      const x = await room(await book({ sheets: [{ name: 'S', rows: rows([['a', 'b'], [1, 2], [3, 4]]) }] }))
      await x.client.call('xlsx.set', 0, [{ r: 5, c: 3, input: 'mine' }])
      await x.client.call('xlsx.set', 0, [{ r: 5, c: 2, input: 'undone' }])
      await x.client.call('xlsx.undo')
      await expect(x.client.call('xlsx.sheetOps', 0, [{ op: 'deleteRows', at: 2, n: 1 }, ...late.slice(1)])).rejects.toThrow()
      await x.settle()
      expect([await x.values(), getLocalHistory(x.client)]).toEqual([['0,0=a', '0,1=b', '1,0=1', '1,1=2', '4,3=mine'], { undo: 1, redo: 0 }])
      x.close()
    })

    test('but not where something else was done meanwhile', async () => {
      const x = await undone()
      const refused = x.client.call('xlsx.sheetOps', 0, late).then(() => 'made', () => 'refused')
      while (x.steps()!.undo < 2) await Promise.resolve()
      await x.client.call('xlsx.set', 0, [{ r: 6, c: 3, input: 'new' }])
      expect(await refused).toBe('refused')
      await x.settle()
      expect([await x.values(), x.steps()]).toEqual([[...x.before, '6,3=new'], { undo: 1, redo: 0 }])
      x.close()
    })

    test('nor where Undo was pressed meanwhile: Redo makes the step again that it took back', async () => {
      const x = await room(await book({ sheets: [{ name: 'S', rows: rows([['a', 'b'], [1, 2]]) }] }))
      const before = await x.values()
      for (const [c, input] of [[2, 'older'], [3, 'undone']] as const) await x.client.call('xlsx.set', 0, [{ r: 5, c, input }])
      await x.client.call('xlsx.undo')
      await x.settle()
      ;(x.collab.session as unknown as { most: number }).most = 1000
      const table = [[{ text: 'long '.repeat(400), span: [1, 2] }, null]] as (PastedSheetCell | null)[][]
      const refused = x.client.call('xlsx.pasteTable', 0, { r: 2, c: 0 }, table, {}).then(() => 'made', () => 'refused')
      while (getLocalHistory(x.client)!.undo < 2) await Promise.resolve()
      // (the paste, and the step before it)
      await Promise.all([x.client.call('xlsx.undo'), x.client.call('xlsx.undo')])
      expect(await refused).toBe('refused')
      ;(x.collab.session as unknown as { most: number }).most = 0
      await x.settle()
      expect(await x.values()).toEqual(before)
      await x.client.call('xlsx.redo')
      await x.settle()
      expect(await x.values()).toEqual([...before, '5,2=older'])
      x.close()
    })

    test('and not where rows moved meanwhile: a row put in again would go to where it was before', async () => {
      const [hub, file] = [new CollabHub(), await book({ sheets: [{ name: 'S', rows: rows([['a', 'b'], [1, 2], [3, 4]]) }] })]
      const [x, other] = [await room(file, hub), await room(file, hub)]
      await x.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 2, n: 1 })
      await x.client.call('xlsx.undo')
      await x.settle()
      // (rows put in wait for the hub: those of the other come in before)
      const moved = other.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 2 })
      await expect(x.client.call('xlsx.sheetOps', 0, [{ op: 'insertRows', at: 6, n: 1 }, { op: 'merge', range: { r0: 0, c0: 0, r1: 0, c1: 1 } }, { op: 'sort', range, col: 0 }])).rejects.toThrow()
      await moved
      for (const c of [x, other]) await c.settle()
      expect(getLocalHistory(x.client)).toEqual({ undo: 0, redo: 0 })
      expect(await x.client.call('xlsx.redo')).toBeNull()
      for (const c of [x, other]) expect(await c.values()).toEqual(['2,0=a', '2,1=b', '3,0=1', '3,1=2', '4,0=3', '4,1=4'])
      for (const c of [x, other]) c.close()
    })
  })
})

test('a value with no format whose text is not that number is typed from the text', async () => {
  const shown = async (text: string, v: number, locale: string) => {
    const b = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['a']]) }] }))
    await b.engine.call('xlsx.pasteTable', [0, { r: 1, c: 0 }, [[{ text, v }]], { locale }])
    return b.shown(0, 1, 0)
  }
  expect(await shown('05.01.2026', 46027, 'en-US')).toBe('05.01.2026')
  expect(await shown('5 janv. 2026', 46027, 'fr-FR')).not.toBe('46027')
  // (and where the text is the number, however it writes it, the value stays)
  expect(await shown('1,235', 1.23456, 'en-US')).toBe('1.23456')
  expect(await shown('46027', 46027, 'en-US')).toBe('46027')
  expect(await shown('1.500,50 Fr.', 1500.5, 'en-US')).toBe('1,500.50')
})

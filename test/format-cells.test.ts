/** #444: what the Format cells dialog reads of a range (`xlsx.formatOf`) and writes to it (`xlsx.format`) */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { CellFormat, FmtPatch, Range } from '../src/core/xlsx/types'
import { book, openBook, rows } from './xlsx-builder'

const src = () => book({ sheets: [{ name: 'S', rows: rows([[1, 2, 3], [4, 5, 6], [7, 8, 9]]) }] })
type Book = Awaited<ReturnType<typeof openBook>>
const at = (r0: number, c0: number, r1 = r0, c1 = c0): Range => ({ r0, c0, r1, c1 })
const of = async (o: Book, range: Range) => (await o.engine.call('xlsx.formatOf', [0, range])) as CellFormat
const set = (o: Book, range: Range, patch: FmtPatch) => o.engine.call('xlsx.format', [0, range, patch])
const thin = { style: 'thin', color: '#ff0000' } as const

const EVERY: FmtPatch = {
  numFmt: '0.000', b: true, u: 'double', color: '#112233', fill: '#ffff00', pattern: 'darkGrid', patternColor: '#00ff00',
  align: 'distributed', valign: 'justify', indent: 2, shrink: true, rotate: -45, direction: 'rtl', locked: false, hidden: true,
}

describe('format cells (#444)', () => {
  test('every property is written, read back, and read again from the saved file', async () => {
    const o = await openBook(await src())
    await set(o, at(0, 0), EVERY)
    expect(await of(o, at(0, 0))).toMatchObject(EVERY as object)
    const again = await openBook((await o.save()).blob)
    expect(await of(again, at(0, 0))).toMatchObject(EVERY as object)
    await o.engine.call('xlsx.undo', [])
    expect(await of(o, at(0, 0))).toMatchObject({ numFmt: 'General', b: false, fill: null, pattern: null, locked: true, hidden: false, indent: 0 })
  })

  test('the lines of a range: edges and those inside, one step; a line not named stays; null takes it away', async () => {
    const o = await openBook(await src())
    const range = at(0, 0, 2, 2)
    await set(o, range, { lines: { top: thin, insideH: { style: 'double' }, insideV: thin, diagonalDown: thin } })
    const read = await of(o, range)
    expect(read.lines).toEqual({ top: thin, bottom: null, left: null, right: null, insideH: { style: 'double', color: '#000000' }, insideV: thin, diagonalDown: thin, diagonalUp: null })
    expect((await of(o, at(1, 1))).lines).toMatchObject({ top: { style: 'double' }, bottom: { style: 'double' }, left: thin, right: thin, diagonalDown: thin })
    await set(o, range, { lines: { insideH: null, diagonalDown: null } })
    expect((await of(o, range)).lines).toMatchObject({ top: thin, insideH: null, insideV: thin, diagonalDown: null })
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.undo', [])
    expect((await of(o, range)).lines).toEqual({ top: null, bottom: null, left: null, right: null, insideH: null, insideV: null, diagonalDown: null, diagonalUp: null })
  })

  test('what the cells differ in is left out, and what is not named stays with each cell', async () => {
    const o = await openBook(await src())
    await set(o, at(0, 0), { b: true, fill: '#ff0000' })
    await set(o, at(0, 1), { i: true, fill: '#00ff00' })
    const both = await of(o, at(0, 0, 0, 1))
    expect([both.b, both.i, both.fill, both.sz]).toEqual([undefined, undefined, undefined, 11])
    // (a pattern over the two fills keeps each cell's color)
    await set(o, at(0, 0, 0, 1), { pattern: 'lightDown' })
    expect([(await of(o, at(0, 0))).fill, (await of(o, at(0, 1))).fill, (await of(o, at(0, 0))).b]).toEqual(['#ff0000', '#00ff00', true])
    await set(o, at(0, 0), { pattern: null })
    expect(await of(o, at(0, 0))).toMatchObject({ fill: '#ff0000', pattern: null })
  })

  test('whole columns: each of their cells, those of rows with none too', async () => {
    const o = await openBook(await src())
    const cols = at(0, 0, 1048575, 1)
    await set(o, cols, { indent: 1, lines: { left: thin, insideV: { style: 'dotted' }, right: thin, insideH: thin } })
    const far = await of(o, at(500, 0))
    expect([far.indent, far.lines.left, far.lines.right, far.lines.top]).toEqual([1, thin, { style: 'dotted', color: '#000000' }, thin])
    expect((await of(o, at(500, 1))).lines.right).toEqual(thin)
    expect((await of(o, cols)).indent).toBe(1)
  })

  test('a value that is not of the format does not reach the file', async () => {
    const o = await openBook(await src())
    await set(o, at(0, 0), { align: '"><x/>', pattern: 'nothing', indent: 1e9, lines: { top: { style: 'x"', color: 'red"' } } } as unknown as FmtPatch)
    const xml = await (await o.save()).text('xl/styles.xml')
    expect(xml).not.toContain('<x/>')
    expect(xml).toContain('indent="250"')
    expect(xml).not.toContain('nothing')
  })

  test('in a room both copies have it, and undo takes it back in both', async () => {
    const hub = new CollabHub()
    const blob = await src()
    const copies = await Promise.all(
      [0, 1].map(async (i) => {
        const client = await DocumentClient.open(blob, { worker: false })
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
    const [a, b] = copies.map((c) => c.client)
    await a.call('xlsx.format', 0, at(0, 0, 1, 1), { ...EVERY, lines: { insideH: thin } })
    await settle()
    expect(await b.call('xlsx.formatOf', 0, at(0, 0, 1, 1))).toEqual(await a.call('xlsx.formatOf', 0, at(0, 0, 1, 1)))
    expect(await b.call('xlsx.formatOf', 0, at(0, 0))).toMatchObject(EVERY as object)
    await a.call('xlsx.undo')
    await settle()
    expect(await b.call('xlsx.formatOf', 0, at(0, 0))).toMatchObject({ numFmt: 'General', locked: true })
  })
})

describe('format cells on a protected sheet (#444)', () => {
  const styles = '<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf applyProtection="1"><protection hidden="1"/></xf></cellXfs></styleSheet>'
  const locked = () => book({ styles, sheets: [{ name: 'S', rows: '<row r="1"><c r="A1" s="1"><f>1+41</f><v>42</v></c></row>', tail: '<sheetProtection sheet="1" formatCells="0"/>' }] })

  test('locked and hidden stay, whoever may format cells; other formats are set', async () => {
    const o = await openBook(await locked())
    for (const patch of [{ locked: false }, { hidden: false }, { locked: false, hidden: false, b: true }]) await expect(set(o, at(0, 0), patch)).rejects.toThrow('protected')
    await expect(o.set(0, 'A1', 'x')).rejects.toThrow('protected')
    await set(o, at(0, 0), { b: true })
    expect(await of(o, at(0, 0))).toMatchObject({ b: true, locked: true, hidden: true, sheetProtected: true })
  })

  test('in a room the other copy keeps them too', async () => {
    const hub = new CollabHub()
    const blob = await locked()
    const copies = await Promise.all(
      [0, 1].map(async (i) => {
        const client = await DocumentClient.open(blob, { worker: false })
        return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 5 * (i + 1)), room: 'p', user: { name: `u${i}` } }) }
      }),
    )
    const [a, b] = copies.map((c) => c.client)
    await new Promise((r) => setTimeout(r, 200))
    await expect(a.call('xlsx.format', 0, at(0, 0), { locked: false })).rejects.toThrow('protected')
    await new Promise((r) => setTimeout(r, 200))
    expect(await b.call('xlsx.formatOf', 0, at(0, 0))).toMatchObject({ locked: true, hidden: true })
  })
})

describe('a protected sheet keeps what protection does to each cell, however a format comes (#444)', () => {
  const styles =
    '<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf fontId="0"/><xf fontId="0" applyProtection="1"><protection hidden="1"/></xf><xf fontId="1" applyProtection="1"><protection locked="0"/></xf></cellXfs></styleSheet>'
  // A1 a hidden formula in a locked cell, B1 an unlocked bold cell
  const rows = '<row r="1"><c r="A1" s="1"><f>1+41</f><v>42</v></c><c r="B1" s="2"><v>1</v></c></row>'
  const make = (protectedSheet = true) => book({ styles, sheets: [{ name: 'S', rows, tail: protectedSheet ? '<sheetProtection sheet="1" formatCells="0"/>' : '' }] })
  const A1 = at(0, 0)
  const B1 = at(0, 1)
  type Book = Awaited<ReturnType<typeof openBook>>
  const painted = async (o: Book, from: Range, to: Range) => set(o, to, { block: await o.engine.call('xlsx.formats', [0, from]) } as FmtPatch)
  const HIDDEN = { locked: true, hidden: true }
  const OPEN = { locked: false, hidden: false }

  test('painted from an unlocked cell: the look comes, the formula stays hidden and its cell locked, and the other way round', async () => {
    const o = await openBook(await make())
    await painted(o, B1, A1)
    expect(await of(o, A1)).toMatchObject({ b: true, ...HIDDEN })
    await expect(o.set(0, 'A1', 'x')).rejects.toThrow('protected')
    const back = await openBook(await make())
    await painted(back, A1, B1)
    expect(await of(back, B1)).toMatchObject({ b: false, ...OPEN })
  })

  test('whole columns, whole rows and formats cleared', async () => {
    for (const to of [at(0, 0, 1_048_575, 0), at(0, 0, 0, 16_383), at(0, 0, 1_048_575, 16_383)]) {
      const o = await openBook(await make())
      await painted(o, B1, to)
      expect(await of(o, A1)).toMatchObject({ b: true, ...HIDDEN })
      // (a place without a cell was locked, and still is)
      expect(await of(o, at(0, 0))).toMatchObject(HIDDEN)
    }
    const o = await openBook(await make())
    await set(o, at(0, 0, 0, 1), { clear: true })
    expect(await of(o, A1)).toMatchObject(HIDDEN)
    expect(await of(o, B1)).toMatchObject({ b: false, ...OPEN })
  })

  test('an unprotected sheet takes the protection with the format, as before', async () => {
    const o = await openBook(await make(false))
    await painted(o, B1, A1)
    expect(await of(o, A1)).toMatchObject({ b: true, ...OPEN })
  })

  test('the other copy of a room has the same', async () => {
    const hub = new CollabHub()
    const blob = await make()
    const copies = await Promise.all(
      [0, 1].map(async (i) => {
        const client = await DocumentClient.open(blob, { worker: false })
        return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 5 * (i + 1)), room: 'k', user: { name: `u${i}` } }) }
      }),
    )
    const [a, b] = copies.map((c) => c.client)
    await new Promise((r) => setTimeout(r, 200))
    await a.call('xlsx.format', 0, A1, { block: await a.call('xlsx.formats', 0, B1) })
    await new Promise((r) => setTimeout(r, 300))
    for (const c of [a, b]) expect(await c.call('xlsx.formatOf', 0, A1)).toMatchObject({ b: true, ...HIDDEN })
  })
})

/** *Duplicate sheet* on the sheet of a CSV or TSV file (#739) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { OpenParams } from '../src/core/worker/protocol'
import { Engine } from '../src/core/worker/engine'
import { COPY_LARGE, COPY_LONG } from '../src/core/xlsx/types'
import { book as xlsx, openBook } from './xlsx-builder'

const FILE = ['name,qty,code', 'Ann,1,007', '"a, ""b""",2.5,=1+1', 'TRUE,43.46666666666667,"two', 'lines"', 'a text wide enough for a column of its own,50%,2024-01-05'].join('\n')
const csv = (text = FILE, name = 'a.csv') => new File([text], name)

async function open(file: Blob, params: OpenParams = {}, load = true) {
  const engine = new Engine(() => {})
  await engine.open(file, params)
  if (load) await engine.call('xlsx.load', [0])
  const text = async (sheet: number) => ((await engine.call('xlsx.text', [sheet, ','])) as Blob).text()
  const block = async (sheet: number) => ((await engine.call('xlsx.block', [sheet, 0, 20])) as any).rows
  const op = (o: unknown) => engine.call('xlsx.bookOp', [o as never]) as Promise<any>
  const set = (sheet: number, r: number, c: number, input: string) => engine.call('xlsx.set', [sheet, [{ r, c, input }]])
  return { engine, text, block, op, set }
}

describe('the sheet of a CSV', () => {
  test('is duplicated: the same cells, kinds, digits and widths', async () => {
    const o = await open(csv())
    const res = await o.op({ op: 'duplicate', index: 0 })
    expect(res.sheets.map((s: any) => s.name)).toEqual(['a', 'a (2)'])
    expect(await o.block(1)).toEqual(await o.block(0))
    expect(await o.text(1)).toBe(await o.text(0))
    expect(await o.text(1)).toContain('43.46666666666667')
    const cols = async (i: number) => {
      const seen: any[] = []
      const e = o.engine as any
      await e.xlsx.loadSheet(i, (p: any) => p.colInfo && seen.push(p.colInfo))
      return seen[0]
    }
    expect(await cols(1)).toEqual(await cols(0))
    expect((await cols(1)).length).toBeGreaterThan(0)
    // (two columns of one width have a text to measure each, one of the default width too)
    const even = await open(csv('0123456789,abcdefghij,12345678\n'))
    await even.op({ op: 'duplicate', index: 0 })
    const seen: any[] = []
    for (const i of [0, 1]) await (even.engine as any).xlsx.loadSheet(i, (p: any) => p.colInfo && seen.push(p.colInfo))
    expect(seen[0].map((c: any) => c.fit)).toEqual(['0123456789', 'abcdefghij', '12345678'])
    expect(seen[1]).toEqual(seen[0])
  })

  test('is duplicated also before it was shown, and while its rows still come in', async () => {
    const early = await open(csv(), {}, false)
    await early.op({ op: 'duplicate', index: 0 })
    expect(await early.text(1)).toBe(await early.text(0))
    const lines = Array.from({ length: 60_000 }, (_, i) => `row ${i},${i}`)
    const long = await open(csv(lines.join('\n')), {}, false)
    const loading = long.engine.call('xlsx.load', [0])
    await long.op({ op: 'duplicate', index: 0 })
    await loading
    expect((await long.text(1)).trim().split(/\r?\n/).at(-1)).toBe('row 59999,59999')
    expect(await long.text(1)).toBe(await long.text(0))
  })

  test('with what was changed in it; each of the two is changed, and taken back, on its own', async () => {
    const o = await open(csv('a,b\n1,2\n'))
    await o.set(0, 2, 0, '=A2+B2')
    await o.set(0, 2, 1, 'sum')
    await o.engine.call('xlsx.format', [0, { r0: 0, c0: 0, r1: 0, c1: 1 }, { b: true }])
    await o.op({ op: 'duplicate', index: 0 })
    expect(await o.text(1)).toContain('3,sum')
    expect((await o.block(1))[0].cells[0][2]).toBe((await o.block(0))[0].cells[0][2])
    await o.set(1, 1, 0, '10')
    expect(await o.text(1)).toContain('12,sum')
    expect(await o.text(0)).toContain('3,sum')
    await o.set(0, 1, 1, '20')
    expect(await o.text(0)).toContain('21,sum')
    expect(await o.text(1)).toContain('12,sum')
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.undo', [])
    expect(await o.text(1)).toBe(await o.text(0))
    await o.engine.call('xlsx.redo', [])
    // a second copy, one of the copy, and both of the rest are there when the first is deleted
    await o.op({ op: 'duplicate', index: 0 })
    await o.op({ op: 'duplicate', index: 1 })
    const res = await o.op({ op: 'delete', index: 0 })
    expect(res.sheets.map((s: any) => s.name)).toEqual(['a (3)', 'a (3) (2)', 'a (2)'])
    const again = await openBook((await o.engine.call('save', [])) as Blob)
    for (const i of [0, 1, 2]) await again.load(i)
    expect([await again.shown(0, 2, 0), await again.shown(1, 2, 0), await again.shown(2, 2, 0)]).toEqual(['3', '3', '12'])
    expect(await again.formula(2, 2, 0)).toBe('=A2+B2')
  })

  test('an empty file, one line, a TSV, and a text file imported as a sheet of a workbook', async () => {
    for (const [text, name] of [['', 'e.csv'], ['one', 'one.csv'], ['a\tb\n1\t2', 't.tsv']]) {
      const o = await open(csv(text, name))
      await o.op({ op: 'duplicate', index: 0 })
      expect(await o.text(1)).toBe(await o.text(0))
    }
    const o = await open(csv())
    await o.engine.call('xlsx.import', [0, csv('x,y\n5,6', 'more.csv') as never, { name: 'more' }])
    await o.op({ op: 'duplicate', index: 1 })
    expect(await o.text(2)).toBe(await o.text(1))
    expect(await o.text(2)).toContain('5,6')
  })
})

describe('refused, with the reason, before anything is changed', () => {
  test('a sheet read by pages, as long as it is one', async () => {
    const o = await open(csv(Array.from({ length: 4000 }, (_, i) => `${i},x`).join('\n')), { residentCells: 2000, pageRows: 100 })
    await expect(o.op({ op: 'duplicate', index: 0 })).rejects.toThrow(COPY_LARGE)
    expect((o.engine as any).xlsx.sheets.length).toBe(1)
    // (an edit goes on as before)
    await o.set(0, 0, 0, 'first')
    expect((await o.text(0)).slice(0, 9)).toContain('first')
  })

  test('a sheet whose copy would take more memory than there may be', async () => {
    const o = await open(csv(`${'1,2,3,4,5,6,7,8\n'.repeat(500_001)}`))
    await expect(o.op({ op: 'duplicate', index: 0 })).rejects.toThrow(COPY_LARGE)
    // the copies made before count too
    const p = await open(csv(`${'1,2,3,4,5,6,7,8\n'.repeat(430_000)}`))
    await p.op({ op: 'duplicate', index: 0 })
    await expect(p.op({ op: 'duplicate', index: 0 })).rejects.toThrow(COPY_LARGE)
  }, 60_000)

  test('a sheet with more rows than Excel’s', async () => {
    const o = await open(csv('1\n'.repeat(1_048_577)))
    await expect(o.op({ op: 'duplicate', index: 0 })).rejects.toThrow(COPY_LONG)
  }, 30_000)
})

describe('in a room', () => {
  const join = async (hub: CollabHub, file: Blob, name: string, params: OpenParams = {}) => {
    const client = await DocumentClient.open(file, { worker: false, ...params } as never)
    await client.call('xlsx.load', 0)
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'r', user: { name } }) }
  }
  const settled = async (...all: Awaited<ReturnType<typeof join>>[]) => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      if (all.every((x) => x.collab.pending === 0 && x.collab.status === 'live') && new Set(all.map((x) => x.collab.session.rev)).size === 1) return
    }
  }
  const csvOf = async (x: Awaited<ReturnType<typeof join>>, i: number) => ((await x.client.call('xlsx.text', i, ',')) as Blob).text()

  test('every copy has the same new sheet, and edits in it go to all', async () => {
    const hub = new CollabHub()
    const [a, b] = [await join(hub, csv(), 'Ann'), await join(hub, csv(), 'Bo')]
    await settled(a, b)
    await a.client.call('xlsx.set', 0, [{ r: 1, c: 1, input: '9' }])
    await a.client.call('xlsx.bookOp', { op: 'duplicate', index: 0 })
    await settled(a, b)
    await b.client.call('xlsx.set', 1, [{ r: 0, c: 0, input: 'copy' }])
    await settled(a, b)
    expect(await csvOf(a, 1)).toBe(await csvOf(b, 1))
    expect(await csvOf(a, 1)).toContain('copy,qty')
    expect(await csvOf(b, 0)).toContain('Ann,9,007')
    expect(await a.client.direct('collab.digest')).toEqual(await b.client.direct('collab.digest'))
    for (const x of [a, b]) x.collab.close()
  })

  test('the one who asks for a copy of a sheet read by pages is told why there is none', async () => {
    const hub = new CollabHub()
    const file = csv(Array.from({ length: 4000 }, (_, i) => `${i},x`).join('\n'))
    const a = await join(hub, file, 'Ann', { residentCells: 2000, pageRows: 100 })
    await settled(a)
    await expect(a.client.call('xlsx.bookOp', { op: 'duplicate', index: 0 })).rejects.toThrow(COPY_LARGE)
    a.collab.close()
  })
})

/** a sum over sheets reads a CSV imported between them (#1153) */
describe('a CSV imported between the sheets of a 3-D reference', () => {
  const book = async () =>
    openBook(
      await xlsx({
        sheets: [
          { name: 'Sheet1', rows: '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>SUM(Sheet1:Sheet3!A1)</f><v>4</v></c></row>' },
          { name: 'Sheet3', rows: '<row r="1"><c r="A1"><v>3</v></c></row>' },
        ],
      }),
    )

  test('is in the sum once its rows are in, also in the file saved, shown or not', async () => {
    for (const show of [true, false]) {
      const o = await book()
      await o.engine.call('xlsx.import', [0, csv('100\n', 'b.csv'), {}])
      if (show) await o.load(1)
      const again = await openBook((await o.engine.call('save', [])) as Blob)
      expect(await again.shown(0, 0, 1)).toBe('104')
      expect(await o.shown(0, 0, 1)).toBe('104')
    }
  })

  test('also a file read by pages', async () => {
    const o = await book()
    const lines = Array.from({ length: 5000 }, () => '100').join('\n')
    await o.engine.call('xlsx.import', [0, csv(lines, 'b.csv'), { residentCells: 1000, pageRows: 500 }])
    await o.load(1)
    expect(await o.shown(0, 0, 1)).toBe('104')
  })
})

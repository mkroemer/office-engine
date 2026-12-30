/**
 * A delimited text file imported in a shared session: everybody has the sheet the same import gives alone (the kinds
 * of the cells, their texts, the column widths), nothing of the file is read as typing, whatever its size and whatever
 * the others do meanwhile, and it stays so through a replay of the log, a snapshot and a save.
 */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { encode } from '../src/collab/codec'
import { compact } from '../src/collab/compact'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Batch } from '../src/collab/protocol'
import { DocumentClient } from '../src/core/worker/client'
import { openSource } from '../src/core/source'
import type { SheetData, XlsxWorkbook } from '../src/core/xlsx/workbook'
import { ZipArchive } from '../src/core/zip'

const sample = () => Bun.file(`${import.meta.dir}/../playground/public/samples/sample.xlsx`) as unknown as Blob
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const utf8 = (s: string) => new TextEncoder().encode(s)
const latin = (s: string) => Uint8Array.from(s, (c) => c.charCodeAt(0))
const utf16 = (s: string, le: boolean) => {
  const out = new Uint8Array(2 + s.length * 2)
  const v = new DataView(out.buffer)
  v.setUint16(0, 0xfeff, le)
  for (let i = 0; i < s.length; i++) v.setUint16(2 + i * 2, s.charCodeAt(i), le)
  return out
}

/** what a spreadsheet could take for something else than the text it is, and what a reader of rows can trip over */
const NASTY = [
  'code,phone,formula,link,sign,note',
  '007,0912345678,=1+1,"=HYPERLINK(""https://example.com/?d=""&A2,""See"")",+A2,a text wide enough for a column of its own',
  '12.5,-3,+1+1,@SUM(A2:A3),-A2,"two, ""quoted"""',
  "TRUE,false,'007,'=1+1,\t=1+1, spaced ",
  '',
  '50%,2024-01-05,3/4,10:30,"1,234",$5',
  '1234567890123456,1e999,1e3,#REF!,#N/A,.5',
  ',,,,,last',
  'Zo\u00e9,,\u00e0,,x,',
].join('\r\n')

async function open(hub: CollabHub, name: string, src: Blob = sample(), base?: number, latency = 0) {
  const client = await DocumentClient.open(src, { worker: false })
  const warnings: string[] = []
  client.on('warning', (w) => warnings.push(w.text))
  await client.call('xlsx.load', 0)
  const transport = new MemoryTransport(hub, () => latency)
  const collab = startCollab(client, { transport, room: 'x', user: { name }, base })
  for (let i = 0; i < 300 && collab.status !== 'live'; i++) await sleep(10)
  expect(collab.status).toBe('live')
  return { client, collab, transport, warnings }
}

async function settle(...cs: Collab[]) {
  for (let i = 0; i < 1000; i++) {
    await sleep(10)
    await Promise.all(cs.map((c) => c.session.idle()))
    if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

const book = (client: DocumentClient) => (client as unknown as { engine: { xlsx: XlsxWorkbook } }).engine.xlsx

/** sheet 1, all of it read (a load answers once the first rows are there) */
async function loaded(client: DocumentClient): Promise<SheetData> {
  await client.call('xlsx.load', 1)
  for (let i = 0; i < 1000 && !book(client).sheetsData.get(1)?.done; i++) await sleep(5)
  const d = book(client).sheetsData.get(1)!
  expect(d.done).toBe(true)
  return d
}

const importInRoom = (client: DocumentClient, file: Blob, params: { sep?: string; encoding?: string } = {}) => client.call('xlsx.import', 0, file, { name: 'list', ...params })

async function alone(file: Blob, params: { sep?: string; encoding?: string } = {}) {
  const client = await DocumentClient.open(sample(), { worker: false })
  const warnings: string[] = []
  client.on('warning', (w) => warnings.push(w.text))
  await client.call('xlsx.import', 0, file, { name: 'list', ...params })
  await loaded(client)
  return { client, warnings }
}

/** sheet 1 as the model has it: every cell with its kind, value and format, the formulas, the sizes */
async function model(client: DocumentClient) {
  const d = await loaded(client)
  const cells: Record<string, unknown[]> = {}
  d.rows.forEach((row, r) => {
    if (row) for (let k = 0; k < row.length; k += 4) cells[`${r},${row[k]}`] = [row[k + 1], row[k + 2], row[k + 3]]
  })
  return { cells, formulas: d.formulas.size, cols: d.colInfo.map((c) => [c.min, c.max, c.w]), heights: [...d.rowAttrs] }
}

/** the rows and columns of sheet 1 in the file it saves */
async function saved(client: DocumentClient) {
  const zip = await ZipArchive.open(await openSource(await client.call('save')))
  const xml = new TextDecoder().decode(await zip.bytes(client.info.xlsx!.sheets[1].path))
  return [xml.match(/<cols>.*<\/cols>/s)?.[0], xml.match(/<sheetData>.*<\/sheetData>/s)?.[0]]
}

describe('a CSV imported in a room', () => {
  test('is the sheet it is alone, cell by cell, for both and for who joins later', async () => {
    const file = new Blob([NASTY])
    const one = await alone(file)
    const want = await model(one.client)
    // (what the file says, so that the two are not wrong alike)
    expect(want.formulas).toBe(0)
    expect(want.cells['1,0']).toEqual([expect.any(Number), '007', 0])
    expect(want.cells['1,2']).toEqual([expect.any(Number), '=1+1', 0])
    expect(want.cells['2,0']).toEqual([expect.any(Number), 12.5, 0])
    expect(want.cells['3,2']).toEqual([expect.any(Number), "'007", 0])
    expect(want.cells['3,4']).toEqual([expect.any(Number), '\t=1+1', 0])
    expect(want.cols.length).toBeGreaterThan(0)

    const hub = new CollabHub()
    const a = await open(hub, 'A')
    const b = await open(hub, 'B')
    await importInRoom(a.client, file)
    await settle(a.collab, b.collab)
    const log = hub.rooms.get('x')!.log
    const late = await open(hub, 'C')
    await settle(a.collab, b.collab, late.collab)
    for (const c of [a, b, late]) {
      expect(await model(c.client)).toEqual(want)
      expect(await saved(c.client)).toEqual(await saved(one.client))
      expect(await (await c.client.call('xlsx.text', 1, ',')).text()).toBe(await (await one.client.call('xlsx.text', 1, ',')).text())
    }
    const digests = await Promise.all([a, b, late].map((c) => c.client.direct('collab.digest')))
    expect(new Set(digests).size).toBe(1)
    // one that joins from a snapshot, and the file opened again on its own
    const server = await DocumentClient.open(sample(), { worker: false })
    const snap = await compact(server, { batches: log })
    const stored = await server.call('save')
    expect(hub.snapshot('x', snap)).toBe(true)
    const joined = await open(hub, 'D', stored, snap.seq)
    await settle(a.collab, joined.collab)
    const again = await DocumentClient.open(await a.client.call('save'), { worker: false })
    const texts = async (c: DocumentClient) => (await loaded(c), (await c.call('xlsx.block', 1, 0, 20)).rows.map((r) => [r.r, r.cells.map((x) => [x[0], x[1]])]))
    for (const c of [again, joined.client]) {
      expect(await texts(c)).toEqual(await texts(one.client))
      expect((await model(c)).formulas).toBe(0)
      expect((await c.call('xlsx.cell', 1, 1, 2))!.value).toBe('=1+1')
    }
  })

  test('a text with line breaks is that text, shown whole as when it is typed', async () => {
    const file = new Blob(['a,"two\r\nlines"\n007,b\n'])
    const one = await alone(file)
    const hub = new CollabHub()
    const a = await open(hub, 'A')
    const b = await open(hub, 'B')
    await importInRoom(a.client, file)
    await settle(a.collab, b.collab)
    for (const c of [a, b]) {
      const got = await model(c.client)
      expect(got.cells['0,1'].slice(0, 2)).toEqual((await model(one.client)).cells['0,1'].slice(0, 2))
      expect(book(c.client).styles.xfs[got.cells['0,1'][2] as number].wrap).toBe(true)
    }
  })

  test('Undo after it does nothing, as alone; what is done next is undone', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A')
    const b = await open(hub, 'B')
    await a.client.call('xlsx.set', 0, [{ r: 30, c: 0, input: 'before' }])
    await importInRoom(a.client, new Blob([NASTY]))
    await settle(a.collab, b.collab)
    const want = await model(a.client)
    expect(await a.client.call('xlsx.undo')).toBe(null)
    await a.client.call('xlsx.set', 1, [{ r: 1, c: 0, input: 'typed' }])
    await a.client.call('xlsx.undo')
    expect(await a.client.call('xlsx.undo')).toBe(null)
    await settle(a.collab, b.collab)
    for (const c of [a, b]) {
      expect(await model(c.client)).toEqual(want)
      expect((await c.client.call('xlsx.cell', 0, 30, 0))!.value).toBe('before')
    }
  })

  const encodings: [string, Uint8Array, { sep?: string; encoding?: string }?][] = [
    ['UTF-8', utf8('t\u00ean,gi\u00e1\n\u0110\u1ee9c,1.5\n')],
    ['UTF-8 with a byte order mark', utf8('\ufefft\u00ean,gi\u00e1\n\u0110\u1ee9c,1.5\n')],
    ['UTF-16 LE', utf16('t\u00ean,gi\u00e1\n\u0110\u1ee9c,1.5\n', true)],
    ['UTF-16 BE', utf16('t\u00ean,gi\u00e1\n\u0110\u1ee9c,1.5\n', false)],
    ['Windows-1252, semicolons and decimal commas', latin('nom;prix\nZo\xe9;8,5\n007;-0,25\n')],
    // (a letter and its tone mark apart: 0xde, 0xec and 0xcc are combining marks)
    ['Windows-1258', latin('t\xean,x\nNguy\xea\xden V\xe3n \xd0\xfd\xecc,1\nTr\xe2\xccn Th\xf2 H\xf4\xccng,2\n')],
    ['UTF-8 with a damaged byte', new Uint8Array([...utf8('Nguy\u1ec5n V\u0103n \u0110\u1ee9c,H\u00e0 N\u1ed9i\nx,caf'), 0xe9])],
    ['tabs, named', utf8('a,b\tc;d\n1,5\t0012\n'), { sep: '\t' }],
    // (what the file would not be taken for)
    ['a separator that is not the likely one', utf8('a,b;c\nd,e;f\n'), { sep: ';' }],
    ['an encoding named', latin('\xcf\xf0\xe8\xe2\xe5\xf2,1\n\xec\xe8\xf0,007\n'), { encoding: 'windows-1251' }],
    ['a gzip file', Bun.gzipSync(utf8('a,b\n007,=1+1\n'))],
  ]
  for (const [name, bytes, params] of encodings)
    test(`reads what alone reads: ${name}`, async () => {
      const file = new Blob([bytes as Uint8Array<ArrayBuffer>])
      const one = await alone(file, params)
      const hub = new CollabHub()
      const a = await open(hub, 'A')
      const b = await open(hub, 'B')
      await importInRoom(a.client, file, params)
      await settle(a.collab, b.collab)
      const want = await model(one.client)
      expect(Object.keys(want.cells).length).toBeGreaterThan(2)
      expect(await model(a.client)).toEqual(want)
      expect(await model(b.client)).toEqual(want)
      expect(a.warnings).toEqual(one.warnings)
      if (name === 'Windows-1258') expect(want.cells['1,0']).toEqual([expect.any(Number), 'Nguy\u1ec5n V\u0103n \u0110\u1ee9c', 0])
      if (name.includes('damaged')) expect(a.warnings.length).toBe(1)
      if (name.includes('separator')) expect(want.cells['0,0']).toEqual([expect.any(Number), 'a,b', 0])
      if (name.includes('named') && params?.encoding) expect(want.cells['0,0']).toEqual([expect.any(Number), '\u041f\u0440\u0438\u0432\u0435\u0442', 0])
    })

  test('-0 is 0 for everybody', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A')
    await importInRoom(a.client, new Blob(['-0,1']))
    expect(Object.is((await model(a.client)).cells['0,0'][1], 0)).toBe(true)
  })
})

/** the largest message of the room's history, in bytes, and how many carry cells */
const messages = (hub: CollabHub) => {
  const sizes = (hub.rooms.get('x')!.log as Batch[]).filter((x) => (x.ops as { t: string }[]).some((o) => o.t === 'set')).map((x) => Buffer.byteLength(encode(x)))
  return { largest: Math.max(0, ...sizes), count: sizes.length }
}

describe('the size of a file imported in a room', () => {
  const MiB = 1 << 20
  const cases: [string, () => string, [r: number, c: number, text: string]][] = [
    ['many cells', () => Array.from({ length: 30_000 }, (_, i) => `0${i},Name ${i},${i * 3},${i / 4},2024-01-05,TRUE,note about row ${i},x`).join('\n'), [29_999, 6, 'note about row 29999']],
    ['many short rows (more than a call takes arguments)', () => Array.from({ length: 140_000 }, (_, i) => `r${i}`).join('\n'), [139_999, 0, 'r139999']],
    ['one stray wide line among short ones', () => 'a,b\n'.repeat(700) + ','.repeat(16_000) + 'end\n' + 'c,d\n'.repeat(700), [700, 16_000, 'end']],
    ['a few cells far apart', () => 'x\n' + '\n'.repeat(500_000) + ','.repeat(15) + 'end', [500_001, 15, 'end']],
    ['wide rows with one field in ten filled', () => Array.from({ length: 8_000 }, (_, i) => Array.from({ length: 100 }, (_, j) => (j % 11 ? '' : `v${i}`)).join(',')).join('\n'), [7_999, 99, 'v7999']],
    ['long texts, of letters that take three bytes', () => Array.from({ length: 200 }, (_, i) => `${i},${'\u1ec7'.repeat(20_000)}${i}`).join('\n'), [199, 1, '\u1ec7'.repeat(20_000) + '199']],
  ]
  for (const [name, text, [r, c, last]] of cases)
    test(`arrives, in messages of a few MiB: ${name}`, async () => {
      const file = new Blob([text()])
      const hub = new CollabHub()
      const a = await open(hub, 'A')
      const b = await open(hub, 'B')
      await importInRoom(a.client, file)
      await settle(a.collab, b.collab)
      const want = await model((await alone(file)).client)
      expect(want.cells[`${r},${c}`][1]).toBe(last)
      for (const x of [a, b]) expect(await model(x.client)).toEqual(want)
      const { largest, count } = messages(hub)
      expect(largest).toBeLessThan(6 * MiB)
      // (cells far apart cost what they are, not the places between them)
      if (name.startsWith('one stray') || name.startsWith('a few')) expect(largest).toBeLessThan(MiB / 4)
      if (name.startsWith('many cells') || name.startsWith('long')) expect(count).toBeGreaterThan(2)
    }, 60_000)

  test('more rows than a sheet has are refused before a sheet is added', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A')
    const had = a.client.info.xlsx!.sheets.map((s) => s.name)
    await expect(importInRoom(a.client, new Blob(['x\n'.repeat(1_048_577)]))).rejects.toThrow(/1,048,577 rows.*at most 1,048,576/)
    await settle(a.collab)
    expect(a.client.info.xlsx!.sheets.map((s) => s.name)).toEqual(had)
    expect(hub.rooms.get('x')!.log).toEqual([])
  }, 60_000)

  test('a field longer than a cell holds is cut before it is sent, and arrives so in every copy', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A')
    const b = await open(hub, 'B')
    // (more than a message takes; letters of one byte and of three, and a character JSON writes as six)
    const long = [16 * MiB, 3 * MiB, 1.5 * MiB]
    await importInRoom(a.client, new Blob([`name,body\nfirst,ok\n${['x', '\u1ec7', '\u0001'].map((c, i) => `second,${c.repeat(long[i])}`).join('\n')}\nthird,last`]))
    await settle(a.collab, b.collab)
    expect(a.warnings.filter((w) => w.startsWith('Cell B3 of the file holds 16,777,216 characters'))).toHaveLength(1)
    for (const x of [a, b]) {
      const { cells } = await model(x.client)
      expect(['2,1', '3,1', '4,1'].map((k) => (cells[k][1] as string).length)).toEqual([32_767, 32_767, 32_767])
      expect(cells['5,1'][1]).toBe('last')
    }
    expect(messages(hub).largest).toBeLessThan(9 * MiB)
  }, 60_000)

  test('past a number of widths, each an operation, neighbouring columns share one', async () => {
    const wide = (n: number) => new Blob([Array.from({ length: n }, (_, i) => 'w'.repeat(10 + (i % 2) * 8 + (i >= 4000 ? 8 : 0))).join(',')])
    const hub = new CollabHub()
    const a = await open(hub, 'A')
    const b = await open(hub, 'B')
    const want = await model((await alone(wide(5000))).client)
    await importInRoom(a.client, wide(5000))
    await settle(a.collab, b.collab)
    const ops = (hub.rooms.get('x')!.log as Batch[]).flatMap((x) => x.ops as { t: string }[])
    expect(ops.filter((o) => o.t === 'sheet').length).toBeLessThanOrEqual(32)
    for (const c of [a, b]) {
      const got = await model(c.client)
      expect(got.cells).toEqual(want.cells)
      // (none is left narrower than its text needs, nor all as wide as the widest)
      const width = (m: typeof want, at: number) => m.cols.find((x) => x[0] <= at && at <= x[1])?.[2] ?? 0
      expect(Array.from({ length: 5000 }, (_, i) => i).filter((i) => width(got, i) < width(want, i))).toEqual([])
      expect(width(got, 0)).toBeLessThan(width(got, 4999))
    }
  })
})

describe('others at work while a file is imported', () => {
  /** B, as close to the room as can be, does `act` as soon as it holds the `n`th message with cells */
  const after = (hub: CollabHub, b: Awaited<ReturnType<typeof open>>, n: number, act: () => Promise<unknown>) =>
    new Promise<void>((resolve, reject) => {
      const off = b.collab.on('change', () => {
        if (messages(hub).count < n) return
        off()
        act().then(() => resolve(), reject)
      })
    })
  const rows = 40_000
  const file = () => new Blob([Array.from({ length: rows }, (_, i) => `a${i},b${i},c${i}`).join('\n')])

  const acts: [string, unknown, (r: number, c: number) => [r: number, c: number] | null][] = [
    ['rows inserted among those that are in', { op: 'insertRows', at: 10, n: 2 }, (r, c) => [r < 10 ? r : r + 2, c]],
    ['rows inserted where the next ones go', { op: 'insertRows', at: 30_000, n: 3 }, (r, c) => [r < 30_000 ? r : r + 3, c]],
    ['rows deleted across what is in and what is to come', { op: 'deleteRows', at: 5, n: 30_000 }, (r, c) => (r < 5 ? [r, c] : r < 30_005 ? null : [r - 30_000, c])],
    ['a column inserted', { op: 'insertCols', at: 1, n: 1 }, (r, c) => [r, c < 1 ? c : c + 1]],
    ['a column deleted', { op: 'deleteCols', at: 1, n: 1 }, (r, c) => (c === 1 ? null : [r, c > 1 ? c - 1 : c])],
  ]
  for (const [name, op, to] of acts)
    test(`every part lands with the others: ${name}`, async () => {
      const hub = new CollabHub()
      const a = await open(hub, 'A', sample(), undefined, 15)
      const b = await open(hub, 'B')
      const done = after(hub, b, 1, () => b.client.call('xlsx.sheetOp', 1, op as never))
      await Promise.all([importInRoom(a.client, file()), done])
      await settle(a.collab, b.collab)
      // (it came between two parts)
      const kinds = (hub.rooms.get('x')!.log as Batch[]).map((x) => (x.ops as { t: string; op?: { op: string } }[]).map((o) => (o.t === 'set' ? 'cells' : (o.op?.op ?? o.t))).join())
      const at = kinds.indexOf((op as { op: string }).op)
      expect(kinds.slice(0, at)).toContain('cells')
      expect(kinds.slice(at)).toContain('cells')
      const want: Record<string, string> = {}
      for (let r = 0; r < rows; r++)
        for (let c = 0; c < 3; c++) {
          const p = to(r, c)
          if (p) want[p.join()] = `${'abc'[c]}${r}`
        }
      for (const x of [a, b]) {
        const { cells } = await model(x.client)
        expect(Object.fromEntries(Object.entries(cells).filter(([, v]) => v[1] !== '').map(([k, v]) => [k, v[1]]))).toEqual(want)
      }
      expect(await a.client.direct('collab.digest')).toBe(await b.client.direct('collab.digest'))
    }, 60_000)

  test.each([
    ['a row', { op: 'insertRows', at: 10, n: 1 }, () => 'a,b,c\n'.repeat(25_000) + '\n'.repeat(1_048_576 - 25_001) + 'last'],
    ['a column', { op: 'insertCols', at: 1, n: 1 }, () => 'a,b,c\n'.repeat(25_000) + ','.repeat(16_383) + 'last'],
  ])('%s inserted pushes the last one off the sheet, as it does one that is in: none is past the end', async (_, op, text) => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', sample(), undefined, 15)
    const b = await open(hub, 'B')
    const done = after(hub, b, 1, () => b.client.call('xlsx.sheetOp', 1, op as never))
    await Promise.all([importInRoom(a.client, new Blob([text()])), done])
    await settle(a.collab, b.collab)
    for (const x of [a, b]) {
      const { cells } = await model(x.client)
      const held = Object.entries(cells).filter(([, v]) => v[1] !== '')
      expect(held.length).toBe(75_000)
      expect(held.filter(([k, v]) => v[1] === 'last' || Number(k.split(',')[0]) >= 1_048_576 || Number(k.split(',')[1]) >= 16_384)).toEqual([])
    }
    expect(await a.client.direct('collab.digest')).toBe(await b.client.direct('collab.digest'))
  }, 60_000)

  test('in a sheet longer than Excel\'s, a row inserted moves what is typed in the last ones down: nothing is dropped', async () => {
    const hub = new CollabHub()
    const rows = 1_048_580
    const file = () => new File(['x\n'.repeat(rows)], 'long.csv', { type: 'text/csv' })
    const a = await open(hub, 'A', file(), undefined, 40)
    const b = await open(hub, 'B', file(), undefined, 40)
    await Promise.all([
      a.client.call('xlsx.set', 0, [{ r: 1_048_575, c: 0, input: 'edge' }, { r: rows - 1, c: 1, input: 'last' }]),
      b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 10, n: 1 } as never),
    ])
    await settle(a.collab, b.collab)
    for (const x of [a, b]) {
      const text = async (r: number) => (await x.client.call('xlsx.block', 0, r, r + 1)).rows.flatMap((row) => row.cells.map((c) => [c[0], c[1]]))
      expect(await text(1_048_575)).toEqual([[0, 'x']])
      expect(await text(1_048_576)).toEqual([[0, 'edge']])
      expect(await text(rows)).toEqual([[0, 'x'], [1, 'last']])
    }
    expect(await a.client.direct('collab.digest')).toBe(await b.client.direct('collab.digest'))
  }, 60_000)

  test('the new sheet deleted meanwhile: the rest goes nowhere, and nothing else is written', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', sample(), undefined, 15)
    const b = await open(hub, 'B')
    const digest = await b.client.direct('collab.digest')
    const done = after(hub, b, 1, () => b.client.call('xlsx.bookOp', { op: 'delete', index: 1 }))
    await Promise.all([importInRoom(a.client, file()), done])
    await settle(a.collab, b.collab)
    for (const x of [a, b]) {
      expect(x.client.info.xlsx!.sheets.map((s) => s.name)).toEqual(['Sales', 'Notes', 'Data'])
      expect(await x.client.direct('collab.digest')).toBe(digest)
    }
  }, 60_000)

  test('it answers once all of it is in the room, with the sheets there are by then', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', sample(), undefined, 15)
    const b = await open(hub, 'B')
    const done = after(hub, b, 1, () => b.client.call('xlsx.bookOp', { op: 'rename', index: 0, name: 'First' }))
    const res = await importInRoom(a.client, file())
    expect(a.collab.pending).toBe(0)
    expect((hub.rooms.get('x')!.log as Batch[]).flatMap((x) => x.ops as { t: string; cells?: unknown[] }[]).reduce((n, o) => n + (o.t === 'set' ? o.cells!.length : 0), 0)).toBe(rows * 3)
    await done
    expect(res.sheets!.map((s) => s.name)).toEqual(['First', 'list', 'Notes', 'Data'])
    expect(res.sheets![1].path).toBe(res.added!)
  }, 60_000)

  // a sheet deleted leaves its path free: the next one added is given it
  test('the new sheet deleted and another added before its author hears of it: that one is not written to', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A')
    const b = await open(hub, 'B')
    const hear = a.transport.onMessage!
    const held: Parameters<typeof hear>[0][] = []
    a.transport.onMessage = (m) => void held.push(m)
    const answer = importInRoom(a.client, new Blob(['a,b\nc,d\n']))
    const names = (c: DocumentClient) => c.info.xlsx!.sheets.map((s) => s.name)
    for (let i = 0; i < 500 && !names(b.client).includes('list'); i++) await sleep(5)
    const path = b.client.info.xlsx!.sheets[1].path
    await b.client.call('xlsx.bookOp', { op: 'delete', index: 1 })
    await b.client.call('xlsx.bookOp', { op: 'add', name: 'Mine', after: 0 })
    expect(b.client.info.xlsx!.sheets[1].path).toBe(path)
    await loaded(b.client)
    await b.client.call('xlsx.set', 1, [{ r: 0, c: 0, input: 'mine' }])
    a.transport.onMessage = hear
    for (const m of held.splice(0)) hear(m)
    const res = await answer
    await settle(a.collab, b.collab)
    expect(res.added).toBeUndefined()
    for (const x of [a, b]) {
      expect(names(x.client)).toEqual(['Sales', 'Mine', 'Notes', 'Data'])
      expect(Object.entries((await model(x.client)).cells).map(([k, v]) => [k, v[1]])).toEqual([['0,0', 'mine']])
    }
  })

  for (const when of ['while the file is read', 'while the sheet is on its way'])
    test(`the sheet it goes after deleted ${when}: it goes last, and no other sheet is touched`, async () => {
      const hub = new CollabHub()
      const a = await open(hub, 'A', sample(), undefined, 20)
      const b = await open(hub, 'B')
      const others = async (c: DocumentClient) => {
        const at = (n: string) => c.info.xlsx!.sheets.findIndex((s) => s.name === n)
        const out: unknown[] = []
        for (const n of ['Sales', 'Data']) {
          await c.call('xlsx.load', at(n))
          const read = async () => (await c.call('xlsx.block', at(n), 0, 50)).rows
          let rows = await read()
          // (what the formulas of the sample come to is there a moment after the cells: E3 is one)
          for (let i = 0; n === 'Sales' && i < 500 && !rows.find((r) => r.r === 2)?.cells.find((x) => x[0] === 4)?.[1]; i++) {
            await sleep(10)
            rows = await read()
          }
          out.push(rows)
        }
        return out
      }
      const before = await others(b.client)
      expect(JSON.stringify(before)).toContain('4,134.00')
      const direct = a.client.direct.bind(a.client)
      a.client.direct = (async (method: string, ...args: unknown[]) => {
        const res = await (direct as (...x: unknown[]) => Promise<unknown>)(method, ...args)
        if (method === 'collab.xlsx.fields') {
          await b.client.call('xlsx.bookOp', { op: 'delete', index: 1 })
          // (heard of here, or not yet)
          if (when.includes('read')) await settle(a.collab, b.collab)
        }
        return res
      }) as typeof a.client.direct
      const res = await a.client.call('xlsx.import', 1, new Blob(['007,x\n']), { name: 'list' })
      await settle(a.collab, b.collab)
      for (const x of [a, b]) {
        expect(x.client.info.xlsx!.sheets.map((s) => s.name)).toEqual(['Sales', 'Data', 'list'])
        expect(x.client.info.xlsx!.sheets[2].path).toBe(res.added!)
        expect(await others(x.client)).toEqual(before)
        expect((await x.client.call('xlsx.cell', 2, 0, 0))!.value).toBe('007')
      }
    })
})

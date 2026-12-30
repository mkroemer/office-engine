/**
 * Copies of a room that have read different amounts of one text file end alike, whatever is done to whole columns
 * meanwhile, and so does one that joins from a snapshot (#652)
 */
import { expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { ByteSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { loadDelimited, type LoadReport } from '../src/core/xlsx/import'
import type { SheetData } from '../src/core/xlsx/workbook'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const WHOLE = 1_048_575
const ROWS = 3000
const TEXT = 'id,amount,note\n' + Array.from({ length: ROWS }, (_, i) => `${i},1,n${i}`).join('\n') + '\n'
const bytes = new TextEncoder().encode(TEXT)

/** the file, read up to `share` of it until `rest()` */
function held(share: number) {
  const gate = Promise.withResolvers<void>()
  const stop = Math.floor(bytes.length * share)
  const source: ByteSource = {
    size: bytes.length,
    read: async (offset, length) => bytes.subarray(offset, offset + length),
    stream(offset, length) {
      const end = Math.min(offset + length, bytes.length)
      let pos = offset
      return new ReadableStream<Uint8Array>({
        async pull(ctrl) {
          if (pos >= end) return ctrl.close()
          if (pos >= stop) await gate.promise
          const next = Math.min(pos + 1024, end, pos < stop ? stop : end)
          ctrl.enqueue(bytes.subarray(pos, next))
          pos = next
        },
      })
    },
  }
  return { source, rest: gate.resolve }
}

/** a copy in the room that has read `share` of the rows */
async function open(hub: CollabHub, name: string, share = 1) {
  const client = await DocumentClient.open(new Blob([TEXT]), { worker: false, name: 'a.csv' })
  const wb = (client as any).engine.xlsx
  const file = held(share)
  wb.loaders.set(wb.sheets[0].path, (d: SheetData, r: LoadReport) => loadDelimited(d, { source: file.source }, r))
  const loading = client.call('xlsx.load', 0)
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'x', user: { name } })
  for (let i = 0; i < 300 && collab.status !== 'live'; i++) await sleep(5)
  await loading
  return { client, collab, rest: file.rest, rows: () => (wb.sheetsData.get(0) as SheetData).maxRow + 1 }
}

async function settle(cs: Collab[]) {
  for (let i = 0; i < 500; i++) {
    await sleep(10)
    const queues = cs.map((c) => c.session.idle())
    await Promise.all(queues)
    if (cs.every((c, k) => c.session.idle() === queues[k]) && cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

const count = async (client: DocumentClient, c: number) => (await client.call('xlsx.stats', 0, { r0: 0, c0: c, r1: WHOLE, c1: c }))!.count

test('a whole column cleared, formatted and brought back, rows and columns put in meanwhile', async () => {
  const hub = new CollabHub()
  const a = await open(hub, 'Ann', 0.25)
  const b = await open(hub, 'Bo', 0.6)
  const c = await open(hub, 'Cy')
  // (each has read its own part of the file)
  await sleep(50)
  expect(a.rows()).toBeLessThan(b.rows())
  expect(b.rows()).toBeLessThan(c.rows())
  const column = (i: number) => ({ r0: 0, c0: i, r1: WHOLE, c1: i })
  const waiting: Promise<unknown>[] = []
  waiting.push(a.client.call('xlsx.sheetOp', 0, { op: 'clear', range: column(1) }))
  await c.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 1, n: 1 })
  await c.client.call('xlsx.set', 0, [{ r: 1, c: 1, input: 'mine' }])
  waiting.push(b.client.call('xlsx.format', 0, column(0), { b: true }))
  await c.client.call('xlsx.sheetOp', 0, { op: 'insertCols', at: 1, n: 1 })
  waiting.push(a.client.call('xlsx.undo'))
  waiting.push(b.client.call('xlsx.sheetOp', 0, { op: 'clear', range: column(2) }))
  await c.client.call('xlsx.set', 0, [{ r: ROWS, c: 3, input: 'end' }])
  a.rest()
  b.rest()
  await Promise.all(waiting)
  const all = [a, b, c]
  await settle(all.map((x) => x.collab))
  const digests = () => Promise.all(all.map((x) => x.client.call('collab.digest')))
  expect(new Set(await digests()).size).toBe(1)

  // one that joins from a snapshot of the room
  const server = await DocumentClient.open(new Blob([TEXT]), { worker: false, name: 'a.csv' })
  const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('x')!.log })))
  expect(hub.snapshot('x', snap)).toBe(true)
  const late = await DocumentClient.open(await server.call('save'), { worker: false, name: 'a.xlsx' })
  await late.call('xlsx.load', 0)
  const joined = startCollab(late, { transport: new MemoryTransport(hub, () => 1), room: 'x', user: { name: 'Di' }, base: snap.seq })
  await settle([...all.map((x) => x.collab), joined])
  for (const x of [a.client, c.client, late]) expect([await count(x, 0), await count(x, 2), await count(x, 3)]).toEqual([await count(b.client, 0), await count(b.client, 2), await count(b.client, 3)])
  // (and goes on alike)
  await late.call('xlsx.sheetOp', 0, { op: 'clear', range: column(0) })
  await c.client.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 0, n: 2 })
  await settle([...all.map((x) => x.collab), joined])
  expect(new Set([...(await digests()), await late.call('collab.digest')]).size).toBe(1)
}, 60_000)

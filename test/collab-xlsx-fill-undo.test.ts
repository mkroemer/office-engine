/** In a room, a fill that writes formulas with numeric results can be taken back: its record reads on every copy. */
import { describe, expect, test } from 'bun:test'
import { book, rows } from './xlsx-builder'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import { DocumentClient } from '../src/core/worker/client'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

describe('in a room, a filled formula can be taken back', () => {
  test('fill down and a series of a formula with a numeric result', async () => {
    const file = await book({ sheets: [{ name: 'S', rows: rows([[1, { f: 'A1*2', v: 2 }]]) }] })
    const hub = new CollabHub()
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'fill', user: { name: 'Ann' } })
    await sleep(40)
    const formula = async (r: number) => ((await client.call('xlsx.cell', 0, r, 1)) as { formula?: string } | undefined)?.formula
    for (const mode of [undefined, 'series'] as const) {
      await client.call('xlsx.sheetOp', 0, { op: 'fill', range: { r0: 0, c0: 1, r1: 2, c1: 1 }, dir: 'down', ...(mode ? { mode, src: { r0: 0, c0: 1, r1: 0, c1: 1 } } : {}) } as never)
      await sleep(40)
      expect(await formula(2)).toBe('=A3*2')
      await client.call('xlsx.undo')
      await sleep(40)
      expect(await formula(2)).toBeUndefined()
    }
    collab.close()
    client.destroy()
  })
})

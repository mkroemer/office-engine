/**
 * Cells a link is asked for while others change the sheet (#413): `heldAfter` keeps to them. Each cell of the sheet has
 * a text of its own, so after any row put in, deleted, sorted or cut and pasted, undone and redone, by two people at
 * once, the held cells are known by their texts.
 */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Range, XlsxEditResult } from '../src/core/xlsx/types'
import { MAX_ROWS } from '../src/core/xlsx/limits'
import { DocumentClient } from '../src/core/worker/client'
import { heldAfter } from '../src/react/xlsx/selection'
import { book, rows } from './xlsx-builder'
import { Rng } from './collab-fuzz-lib'

const PATH = 'xl/worksheets/sheet1.xml'
const g = (r0: number, c0: number, r1 = r0, c1 = c0): Range => ({ r0, c0, r1, c1 })
const shift = (axis: 'row' | 'col', at: number, n: number): XlsxEditResult => ({ relocated: { kind: 'shift', sheet: PATH, axis, at, n } }) as XlsxEditResult

describe('heldAfter', () => {
  test('rows and columns put in and deleted', () => {
    expect(heldAfter([g(2, 1, 4, 2)], shift('row', 2, 1), PATH)).toEqual([g(3, 1, 5, 2)])
    expect(heldAfter([g(2, 1, 4, 2)], shift('row', 3, 2), PATH)).toEqual([g(2, 1, 6, 2)])
    expect(heldAfter([g(2, 1, 4, 2)], shift('row', 5, 2), PATH)).toEqual([g(2, 1, 4, 2)])
    expect(heldAfter([g(2, 1, 4, 2)], shift('row', 1, -2), PATH)).toEqual([g(1, 1, 2, 2)])
    expect(heldAfter([g(2, 1, 4, 2)], shift('row', 4, -9), PATH)).toEqual([g(2, 1, 3, 2)])
    expect(heldAfter([g(2, 1, 4, 2)], shift('row', 2, -3), PATH)).toBeUndefined()
    expect(heldAfter([g(2, 1, 4, 2), g(8, 0)], shift('row', 2, -3), PATH)).toEqual([g(5, 0)])
    expect(heldAfter([g(2, 1, 4, 2)], shift('col', 0, 1), PATH)).toEqual([g(2, 2, 4, 3)])
    expect(heldAfter([g(2, 1, 4, 2)], shift('row', 2, 1), 'xl/worksheets/sheet2.xml')).toEqual([g(2, 1, 4, 2)])
    // (whole columns stay whole; the last row does not go over the edge)
    expect(heldAfter([g(0, 1, MAX_ROWS - 1, 1)], shift('row', 5, 3), PATH)).toEqual([g(0, 1, MAX_ROWS - 1, 1)])
    expect(heldAfter([g(MAX_ROWS - 1, 1)], shift('row', 5, 3), PATH)).toBeUndefined()
  })
  test('the last row of a table, which stays emptied, is gone too', () => {
    const res = { ...shift('row', 3, -2), keptRow: true } as unknown as XlsxEditResult
    expect(heldAfter([g(2, 0)], res, PATH)).toBeUndefined()
    expect(heldAfter([g(1, 0)], res, PATH)).toEqual([g(1, 0)])
  })
  test('rows sorted: each goes with its row; without the order it is not known where', () => {
    const sort = (sorted?: number[]) => ({ relocated: { kind: 'sort', sheet: PATH, range: g(1, 0, 4, 2) }, sorted }) as XlsxEditResult
    expect(heldAfter([g(1, 0, 2, 0)], sort([2, 0, 3, 1]), PATH)).toEqual([g(2, 0), g(4, 0)])
    expect(heldAfter([g(1, 0, 4, 1)], sort([2, 0, 3, 1]), PATH)).toEqual([g(1, 0, 4, 1)])
    expect(heldAfter([g(6, 0)], sort(), PATH)).toEqual([g(6, 0)])
    expect(heldAfter([g(2, 0)], sort(), PATH)).toBeUndefined()
  })
  test('cells cut and pasted; to another sheet they are gone', () => {
    const move = (to: string) => ({ relocated: { kind: 'move', from: PATH, to, range: g(1, 0, 2, 1), dr: 5, dc: 1 } }) as XlsxEditResult
    expect(heldAfter([g(1, 0)], move(PATH), PATH)).toEqual([g(6, 1)])
    expect(heldAfter([g(1, 0)], move('xl/worksheets/sheet2.xml'), PATH)).toBeUndefined()
    expect(heldAfter([g(2, 0, 3, 0)], move(PATH), PATH)!.sort((a, b) => a.r0 - b.r0)).toEqual([g(3, 0), g(7, 1)])
  })
})

const [R, C] = [10, 5]
const grid = Array.from({ length: R }, (_, r) => Array.from({ length: C }, (_, c) => `${String.fromCharCode(97 + ((r * 7 + c * 3) % 10))}${r}.${c}`))
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const FROM = Number(process.env.HELD_FROM ?? 1)
const SEEDS = Number(process.env.HELD_SEEDS ?? 25)

test('held cells keep to their cells, whatever two others do at once', async () => {
  const kinds: Record<string, number> = {}
  for (let seed = FROM; seed < FROM + SEEDS; seed++) {
    const rng = new Rng(seed * 7717 + 3)
    const hub = new CollabHub()
    const all = await Promise.all(
      ['Ann', 'Bo', 'Cy'].map(async (name, i) => {
        const client = await DocumentClient.open(await book({ sheets: [{ name: 'Data', rows: rows(grid) }, { name: 'Other', rows: rows([['x']]) }] }), { worker: false, name: 'a.xlsx' })
        return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1 + i), room: 'x', user: { name } }) }
      }),
    )
    const settle = async () => {
      for (let i = 0; i < 400; i++) {
        await sleep(3)
        await Promise.all(all.map((x) => x.collab.session.idle()))
        if (all.every((x) => x.collab.pending === 0 && x.collab.status === 'live') && new Set(all.map((x) => x.collab.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    await settle()
    const a = all[0].client
    await a.call('xlsx.load', 0)
    while (!(a as any).engine.xlsx.sheetsData.get(0)?.done) await sleep(2)
    const texts = async () => {
      const at = new Map<string, string>()
      for (const row of (await a.call('xlsx.block', 0, 0, 80))!.rows) for (const [c, text] of row.cells) if (/^[a-j]\d/.test(String(text))) at.set(`${row.r},${c}`, String(text))
      return at
    }
    const inside = (list: Range[], key: string) => { const [r, c] = key.split(',').map(Number); return list.some((x) => r >= x.r0 && r <= x.r1 && c >= x.c0 && c <= x.c1) }
    const some = () => { const [r, c] = [rng.int(R), rng.int(C)]; return g(r, c, Math.min(R - 1, r + rng.int(3)), Math.min(C - 1, c + rng.int(2))) }
    let held: Range[] | undefined = Array.from({ length: 1 + rng.int(2) }, some)
    const mine = new Set([...(await texts())].filter(([k]) => inside(held!, k)).map(([, t]) => t))
    expect(mine.size).toBeGreaterThan(0)
    /** those that were gone once: Undo brings back cells that are no more held */
    const lost = new Set<string>()
    const log: string[] = []
    a.on('collab:xlsx', (res) => {
      if (res.rebased || !held) return
      held = heldAfter(held, res, PATH)
      log.push(`  ${JSON.stringify(res.relocated)} ${res.sorted ?? ''} -> ${JSON.stringify(held)}`)
    })
    for (let step = 0; step < 6 && held; step++) {
      const drawn = [1, 2].map(() => rng.pick(['insertRows', 'insertCols', 'deleteRows', 'deleteCols', 'sort', 'sort', 'move', 'move', 'undo', 'redo']))
      // (cells cut and pasted while another changes the rows they are in are no move any more, for formulas neither: text
      // is cleared here and written there. So those, and what takes them back, are made one at a time.)
      const alone = drawn.some((k) => k === 'move' || k === 'undo' || k === 'redo')
      await Promise.all(
        (alone ? [all[1 + rng.int(2)]] : all.slice(1)).map(async ({ client }, who) => {
          const kind = alone ? drawn.find((k) => k === 'move' || k === 'undo' || k === 'redo')! : drawn[who]
          kinds[kind] = (kinds[kind] ?? 0) + 1
          const at = rng.int(R)
          const n = 1 + rng.int(2)
          const area = some()
          const [dr, dc] = [rng.int(12), rng.int(6)]
          log.push(`${who} ${kind} ${at} ${n} ${JSON.stringify(area)} ${dr},${dc}`)
          try {
            if (kind === 'undo') await client.call('xlsx.undo')
            else if (kind === 'redo') await client.call('xlsx.redo')
            else if (kind === 'sort') await client.call('xlsx.sheetOp', 0, { op: 'sort', range: g(Math.min(at, 6), 0, Math.min(at, 6) + 3, C + 1), col: rng.int(C) })
            else if (kind === 'move') {
              const clip = await client.call('xlsx.copy', 0, area)
              if (clip) await client.call('xlsx.sheetOp', 0, { op: 'paste', range: g(area.r0 + dr, area.c0 + dc, area.r1 + dr, area.c1 + dc), cells: clip.cells, from: { sheet: clip.sheet, r0: area.r0, c0: area.c0 }, moved: true, clears: true })
            } else await client.call('xlsx.sheetOp', 0, { op: kind as 'insertRows', at: kind.endsWith('Cols') ? at % C : at, n })
          } catch {
            // (refused: nothing changed)
          }
        }),
      )
      await settle()
      const now = await texts()
      const there = new Map([...now].map(([k, t]) => [t, k]))
      // (gone while one of them is there: only of a sort whose order did not come with it)
      if (!held) expect([...mine].filter((t) => there.has(t) && !lost.has(t)), `seed ${seed}\n${log.join('\n')}`).toEqual([])
      if (!held) break
      for (const t of mine) {
        const k = there.get(t)
        if (!k) lost.add(t)
        else if (!lost.has(t) && !inside(held, k)) throw new Error(`seed ${seed}: ${t} is at ${k}, held is ${JSON.stringify(held)}\n${log.join('\n')}`)
      }
    }
    for (const x of all) (x.collab.close(), x.client.destroy())
  }
  expect(Object.keys(kinds).length).toBeGreaterThan(6)
}, 120_000)

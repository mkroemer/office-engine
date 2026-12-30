/** Find counts all the matches, returns those asked for, and searches rows that came in without the others (#740) */
import { expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import type { FindResult } from '../src/core/xlsx/types'

const csv = new Blob(['a\n' + Array.from({ length: 5000 }, (_, i) => `x${i}`).join('\n') + '\n'])

async function open(params: Record<string, unknown> = {}) {
  const engine = new Engine(() => {})
  await engine.open(csv, { name: 'a.csv', ...params })
  await engine.call('xlsx.load', [0])
  for (;;) {
    const found = (await engine.call('xlsx.findPart', [0, 'x', {}, {}])) as FindResult
    if (found.done) return { engine, found }
    await new Promise((r) => setTimeout(r, 10))
  }
}

for (const [name, params] of [['in memory', {}], ['read by pages', { residentCells: 1000, pageRows: 1024 }]] as const) {
  test(`the count is of all matches, and any of them can be had (a sheet ${name})`, async () => {
    const { engine, found } = await open(params)
    expect(found.total).toBe(5000)
    expect(found.rows).toBe(5001)
    const part = async (p: { from?: number; r0?: number }) => (await engine.call('xlsx.findPart', [0, 'x', {}, p])) as FindResult
    expect((await part({ from: 4998 })).matches.map((m) => m.r)).toEqual([4999, 5000])
    // the rows from one on: those before it are not counted again
    const later = await part({ r0: 4000 })
    expect([later.total, later.matches[0].r]).toEqual([1001, 4000])
    // one that is past the last (matches that went meanwhile) gives the last ones
    expect((await part({ from: 9000 })).total).toBe(5000)
    // as before for who asks for the matches alone
    expect(((await engine.call('xlsx.find', [0, 'x1234', {}])) as unknown[]).length).toBe(1)
  })
}

test('a search given a time stops after a block, says how far, and goes on from there to the same answer', async () => {
  for (const params of [{}, { residentCells: 1000, pageRows: 1024 }]) {
    const { engine } = await open(params)
    const part = async (p: { from?: number; r0?: number; ms?: number; limit?: number }) => (await engine.call('xlsx.findPart', [0, 'x', {}, p])) as FindResult
    let [r0, total, slices] = [0, 0, 0]
    const rows: number[] = []
    for (;;) {
      const res = await part({ r0, ms: 0, from: Math.max(0, 4990 - total), limit: 5 - rows.length })
      for (const m of res.matches) rows.push(m.r)
      total += res.total
      slices++
      r0 = res.rows
      if (res.done) break
      expect(res.rows).toBeLessThan(5001)
    }
    expect([slices, total, r0]).toEqual([5, 5000, 5001])
    expect(rows).toEqual([4991, 4992, 4993, 4994, 4995])
  }
})

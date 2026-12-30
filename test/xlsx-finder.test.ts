/**
 * Find in a sheet that is edited while it is searched: rows inserted, deleted, written and undone between the slices.
 * Once the edits stop, the count and the matches held are those of a fresh search.
 */
import { expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import type { FindPart, FindResult } from '../src/core/xlsx/types'
import { Finder, type FindState } from '../src/react/xlsx/finder'

const ROWS = 5000
const csv = new Blob([Array.from({ length: ROWS }, (_, i) => (i % 3 ? `x${i}` : `o${i}`)).join('\n') + '\n'])

for (const seed of [1, 2, 3, 4, 5, 6])
  test(`a sheet edited between the slices of a search, run ${seed}`, async () => {
    let state = seed
    const rnd = (n: number) => (state = (state * 48271) % 2147483647) % n
    const engine = new Engine(() => {})
    await engine.open(csv, { name: 'a.csv' })
    await engine.call('xlsx.load', [0])
    const search = async (part: FindPart) => (await engine.call('xlsx.findPart', [0, 'x', {}, part])) as FindResult
    while (!(await search({})).done) await Bun.sleep(5)

    let [stamp, edits, calls, at] = [0, 25, 0, rnd(3000)]
    const edit = async () => {
      const [kind, r] = [rnd(5), rnd(ROWS)]
      if (kind === 0) await engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: r, n: 1 + rnd(1500) }])
      else if (kind === 1) await engine.call('xlsx.sheetOp', [0, { op: 'deleteRows', at: r, n: 1 + rnd(1500) }])
      else if (kind === 2) await engine.call('xlsx.set', [0, [{ r, c: 0, input: 'x new' }, { r: r + 1, c: 0, input: '' }]])
      else if (kind === 3) await engine.call('xlsx.set', [0, [{ r: rnd(50), c: 1, input: 'x beside' }]])
      else await engine.call('xlsx.undo', [])
      stamp++
      finder.wake()
    }
    let shown: FindState | undefined
    const finder: Finder = new Finder({
      search: async (part) => {
        calls++
        if (edits > 0 && !rnd(3)) {
          edits--
          await edit()
        }
        return search({ ...part, ms: 0 })
      },
      stamp: () => stamp,
      extent: () => '',
      at: () => at,
      show: (s) => (shown = s),
      pause: async () => {},
    })
    const running = finder.run()
    for (let quiet = 0, last = -1; quiet < 5; quiet = calls === last ? quiet + 1 : 0) {
      last = calls
      await Bun.sleep(10)
      // the user goes to a match, far from those held now and then
      if (shown?.total && !rnd(3)) await finder.matchAt((at = rnd(shown.total)))
      // and the sheet changes while nothing is searched too
      if (edits > 0 && calls === last) {
        edits--
        await edit()
        quiet = 0
      }
    }
    const all = await search({ limit: 1e6 })
    expect(shown!.done).toBe(true)
    expect(shown!.total).toBe(all.total)
    const held = await search({ from: shown!.from })
    expect(shown!.matches.slice(0, 50)).toEqual(held.matches.slice(0, 50))
    expect(shown!.matches.length).toBe(held.matches.length)
    for (const i of [0, all.total - 1, rnd(all.total)]) expect(await finder.matchAt(i)).toEqual((await search({ from: i, limit: 1 })).matches[0])
    finder.stop()
    await running
  })

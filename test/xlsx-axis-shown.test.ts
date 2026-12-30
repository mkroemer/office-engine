/** The rows and columns of an axis that show, found without going over those between (#1156) */
import { describe, expect, test } from 'bun:test'
import { Axis } from '../src/react/xlsx/axis'

/** what `next`, `prev` and `shown` say, against the sizes one by one */
function agrees(axis: Axis, n: number) {
  const takes = Array.from({ length: n }, (_, i) => axis.size(i) > 0)
  for (let i = -2; i < n; i++) {
    const next = takes.findIndex((t, k) => t && k >= i)
    if (next >= 0) expect([i, axis.next(i)]).toEqual([i, next])
    else expect(axis.next(i)).toBeGreaterThanOrEqual(n)
    expect([i, axis.prev(i)]).toEqual([i, takes.lastIndexOf(true, i < 0 ? -n - 1 : i)])
  }
  for (const [a, b] of [[0, n - 1], [3, 17], [9, 9], [12, 4]])
    expect([...axis.shown(a, b)]).toEqual(takes.flatMap((t, i) => (t && i >= a && i <= b ? [i] : [])))
}

describe('Axis: the indexes that show', () => {
  for (const rest of [undefined, 0])
    test(rest === 0 ? 'where those not listed are hidden' : 'where some are hidden', () => {
      let seed = 7
      const rand = (n: number) => (seed = (seed * 48271) % 2147483647) % n
      for (let round = 0; round < 200; round++) {
        const axis = new Axis(20, rest)
        for (let k = rand(8); k > 0; k--) {
          const at = rand(40)
          axis.setRange(at, at + rand(10), [0, 20, 30][rand(3)])
        }
        axis.skip = round % 3 ? 0 : rand(12)
        // (past the last one set, as far as the rows go: none shows where the rest are hidden)
        agrees(axis, 70)
      }
    })

  test('a long stretch with no room is passed in one step, and seen again once it shows', () => {
    const axis = new Axis(20, 0)
    axis.set(0, 20)
    axis.set(1_048_575, 20)
    const from = performance.now()
    for (let k = 0; k < 10_000; k++) expect([...axis.shown(0, 1_048_575)]).toEqual([0, 1_048_575])
    expect(performance.now() - from).toBeLessThan(2000)
    axis.set(500, 20)
    expect(axis.next(1)).toBe(500)
    expect(axis.prev(1_048_574)).toBe(500)
    expect(axis.next(1_048_576)).toBe(Infinity)
  })

  test('one only out of view counts when asked from the start', () => {
    const axis = new Axis(20)
    axis.set(2, 0)
    axis.skip = 5
    expect(axis.next(0)).toBe(5)
    expect(axis.next(0, 0)).toBe(0)
    expect(axis.next(2, 0)).toBe(3)
    expect(axis.prev(4)).toBe(-1)
  })
})

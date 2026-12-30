import { describe, expect, test } from 'bun:test'
import { sameBlock } from '../src/react/docx/place'

describe('the block at the top of the page, found again in the document built anew (#840)', () => {
  const was = ['a', 'b', '', 'c', 'd', '', 'e', 'f']
  const at = was.indexOf('c')
  const found = (now: string[], i = at) => sameBlock(was, i, now)

  test('changes before and after it', () => {
    expect(found(was)).toBe(at)
    expect(found(['a', 'x', 'y', 'b', '', 'c', 'd', '', 'e', 'f'])).toBe(5)
    expect(found(['', 'c', 'd', '', 'e', 'f'])).toBe(1)
    expect(found(['a', 'b', '', 'c', 'd', '', 'e', 'f', 'more'])).toBe(at)
  })
  test('typed in, split, gone', () => {
    expect(found(['a', 'b', '', 'c!', 'd', '', 'e', 'f'])).toBe(at)
    expect(found(['a', 'b', '', 'c', 'c2', 'd', '', 'e', 'f'])).toBe(at)
    expect(found(['a', 'b'])).toBe(1)
    expect(found([])).toBe(0)
  })
  test('between two changes: the one that reads the same with what follows it', () => {
    expect(found(['new', 'a', 'b', '', 'c', 'd', '', 'e', 'f!'])).toBe(4)
    // (the same words elsewhere are not taken for it)
    expect(found(['c', 'z', 'a', 'b', '', 'c', 'd', '', 'e', 'f!'])).toBe(5)
    // an empty paragraph, of which there are several
    expect(found(['n', 'a', 'b', '', 'c', 'd', '', 'e', 'f!'], 2)).toBe(3)
  })
  test('a long document: time grows with its length, not with its square', () => {
    const time = (n: number) => {
      const old = Array.from({ length: n }, () => 'same')
      const now = ['first', ...old.slice(0, -1), 'last']
      const from = performance.now()
      for (let i = 0; i < 20; i++) sameBlock(old, n >> 1, now)
      return performance.now() - from
    }
    time(20_000)
    expect(time(200_000) / Math.max(1, time(20_000))).toBeLessThan(40)
  })
})

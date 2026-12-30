/** Where a handle and a turn put a shape (#229) */
import { describe, expect, test } from 'bun:test'
import type { Box } from '../src/core/pptx/types'
import { aligned, distributed, alongBox, resizeBox, turnBox, type Handle } from '../src/react/pptx/shapes'

/** where the point (`u`, `v`) of the box, -1 to 1 from its centre, is on the slide */
function corner(b: Box, u: number, v: number): [number, number] {
  const r = ((b.rot ?? 0) * Math.PI) / 180
  const x = (u * b.w) / 2
  const y = (v * b.h) / 2
  return [b.x + b.w / 2 + x * Math.cos(r) - y * Math.sin(r), b.y + b.h / 2 + x * Math.sin(r) + y * Math.cos(r)]
}
const near = (a: [number, number], b: [number, number]) => {
  expect(a[0]).toBeCloseTo(b[0], 6)
  expect(a[1]).toBeCloseTo(b[1], 6)
}
const SIGN: Record<Handle, [number, number]> = { nw: [-1, -1], n: [0, -1], ne: [1, -1], e: [1, 0], se: [1, 1], s: [0, 1], sw: [-1, 1], w: [-1, 0] }

describe('a handle (#229)', () => {
  test('moves along the shape’s own axes; the side across stays where it is, also past it', () => {
    for (const rot of [0, 30, 90, 217]) {
      for (const [handle, [u, v]] of Object.entries(SIGN) as [Handle, [number, number]][]) {
        for (const [dx, dy] of [[40, 25], [-500, -400]]) {
          const b: Box = { x: 100, y: 50, w: 200, h: 120, rot }
          const to = resizeBox(b, handle, ...alongBox(rot, dx, dy), false, true)
          // past the other side, the box is flipped and the corner that stayed is on its other side
          const fu = to.flipH ? -u : u
          const fv = to.flipV ? -v : v
          near(corner(to, -fu, -fv), corner(b, -u, -v))
          // the handle has gone with the pointer, as far as it can along the sides it moves
          if (u && v) near(corner(to, fu, fv), [corner(b, u, v)[0] + dx, corner(b, u, v)[1] + dy])
          expect(to.rot).toBe(rot)
          expect(!!to.flipH).toBe(u !== 0 && 200 + u * alongBox(rot, dx, dy)[0] < 0)
          expect(!!to.flipV).toBe(v !== 0 && 120 + v * alongBox(rot, dx, dy)[1] < 0)
        }
      }
    }
  })

  test('a shape turned a quarter gets higher along what is now sideways', () => {
    const b: Box = { x: 100, y: 100, w: 100, h: 300, rot: 90 }
    // (the bottom of the shape is at its left now)
    const to = resizeBox(b, 's', ...alongBox(90, -100, 0), false, true)
    expect(to.h).toBeCloseTo(400)
    expect(to.w).toBe(100)
  })

  test('a corner keeps the proportions when asked, past the other side too', () => {
    const b: Box = { x: 0, y: 0, w: 200, h: 100 }
    expect(resizeBox(b, 'se', 200, 0, true, true)).toMatchObject({ x: 0, y: 0, w: 400, h: 200 })
    const past = resizeBox(b, 'se', -600, 0, true, true)
    expect(past).toMatchObject({ x: -400, y: 0, w: 400, h: 200, flipH: true })
    expect(past.flipV).toBeUndefined()
    // (of a side there are none to keep)
    expect(resizeBox(b, 'e', 100, 40, true, true)).toMatchObject({ w: 300, h: 100 })
  })

  test('a graphic frame has no flips: it stops short of the other side', () => {
    expect(resizeBox({ x: 0, y: 0, w: 200, h: 100 }, 'e', -500, 0, false, false)).toMatchObject({ x: 0, w: 4, h: 100 })
  })

  test('a turn is in whole degrees, or in steps', () => {
    const b: Box = { x: 0, y: 0, w: 10, h: 10, rot: 350 }
    expect(turnBox(b, 22.4).rot).toBe(12)
    expect(turnBox(b, 22.4, 15).rot).toBe(15)
    expect(turnBox(b, -351, 1).rot).toBe(359)
  })
})

describe('align and distribute (#383)', () => {
  const slide = { x: 0, y: 0, w: 1000, h: 500 }
  const a = { x: 10, y: 10, w: 100, h: 50 }
  // turned by a quarter: it is seen 20 wide and 80 high, from x 230 to 250
  const b = { x: 200, y: 100, w: 80, h: 20, rot: 90 }
  const c = { x: 600, y: 300, w: 100, h: 100 }

  test('several line up with one another by what is seen of each, one alone with the slide', () => {
    expect(aligned([a, b, c], 'left', slide).map((x) => x.x)).toEqual([10, -20, 10])
    expect(aligned([a, b, c], 'bottom', slide).map((x) => x.y)).toEqual([350, 350, 300])
    expect(aligned([b], 'right', slide)[0].x).toBe(950)
  })

  test('the gaps between them come out equal, the outermost stay; fewer than three stay as they are', () => {
    const out = distributed([c, a, b], 'x')
    expect([out[0].x, out[1].x]).toEqual([600, 10])
    // (from 110 to 600, less the 20 that b takes: 235 on either side of it)
    expect(out[2].x + 30).toBe(345)
    expect(distributed([a, c], 'x')).toEqual([a, c])
  })
})

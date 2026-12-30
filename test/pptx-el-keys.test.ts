/** The names of a slide's elements from one drawing to the next (#433) */
import { expect, test } from 'bun:test'
import type { SlideEl } from '../src/core/pptx/types'
import { elKeys } from '../src/react/pptx/Slide'

const el = (t: 'shape' | 'pic', top: number, sid?: number) => ({ t, top, ...(sid === undefined ? {} : { sid }) }) as unknown as SlideEl
const idOf = (e: SlideEl) => (e as { sid?: number }).sid

test('a shape has the same name in a group, in a group in it and out of it again', () => {
  const alone = elKeys([el('shape', 3, 3), el('shape', 4, 4), el('pic', 6)])
  const grouped = elKeys([el('pic', 6), el('shape', 90, 3), el('shape', 90, 4)])
  const twice = elKeys([el('pic', 91), el('shape', 91, 3), el('shape', 91, 4)])
  expect(grouped.slice(1)).toEqual(alone.slice(0, 2))
  expect(twice.slice(1)).toEqual(alone.slice(0, 2))
})

test('made-up slides: no name twice, and what is put before, taken out or grouped changes no name of a shape', () => {
  let x = 1
  const rand = (n: number) => (x = (x * 1103515245 + 12345) % 2147483648) % 65536 % n
  for (let seed = 1; seed <= 300; seed++) {
    x = seed
    // (some without an id, as those of the layout, and some ids twice, as a damaged file has)
    const els = Array.from({ length: 1 + rand(12) }, (_, i) => {
      const id = 2 + (rand(6) ? i : rand(4))
      return rand(3) ? el('shape', rand(4) ? id : 100, id) : el('pic', rand(3) ? id : 100)
    })
    expect(new Set(elKeys(els)).size).toBe(els.length)
    const once = els.filter((e) => idOf(e) !== undefined && els.filter((o) => idOf(o) === idOf(e)).length === 1)
    const named = (list: SlideEl[]) => once.map((e) => elKeys(list)[list.findIndex((o) => idOf(o) === idOf(e))])
    const was = named(els)
    expect(named([el('pic', 200), el('shape', 201, 201), ...els])).toEqual(was)
    expect(named(els.filter((e) => once.includes(e)))).toEqual(was)
    expect(named(els.map((e) => ({ ...e, top: 300 })))).toEqual(was)
    expect(named([...els].reverse())).toEqual(was)
  }
})

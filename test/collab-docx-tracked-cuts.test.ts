/** Tracked replacements and undoing changes of case in a shared document keep whole letters (#1174) */
import { describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { plen, type RRun, type Sel } from '../src/react/edit/rich'
import { para } from './docx-builder'
import { docxRoom } from './docx-room'

const range = (a: string, o: number, f: string, e: number): Sel => ({ a: { pa: a, o }, f: { pa: f, o: e } })
const original = (blocks: Block[]) =>
  blocks.map((p) => (p.t === 'p' ? p.runs.filter((r) => !r.tc || (r.tc.k !== 'ins' && !r.tc.ins)).map((r) => (r.t === 'text' ? r.text : '')).join('') : ''))

/** no half of a surrogate pair alone */
const whole = (s: string) => {
  try {
    encodeURIComponent(s)
    return true
  } catch {
    return false
  }
}

describe('concurrent tracked replacements after Change case', () => {
  for (const first of ['Ann', 'Bob'])
    test.each([
      ['Change case across both paragraphs, Bob deletes', 5, 0, 9, 0, 5, false],
      ['Change case on part of a word, Bob replaces', 2, 0, 7, 0, 5, true],
      ['Change case on part of a word, overlapping replacements', 2, 0, 8, 1, 6, true],
    ] as const)(`${first} first: %s`, async (_, changed, a0, a1, b0, b1, replaces) => {
      const { a, b, shows } = await docxRoom(para('abc') + para('def'), original)
      a.ed.setTracking(true)
      b.ed.setTracking(true)
      await shows()
      const at = (c: typeof a, s: number, e: number): Sel => {
        const l = plen(c.ed.para('0')!.runs as RRun[])
        const pos = (x: number) => (x > l ? { pa: '1', o: x - l - 1 } : { pa: '0', o: x })
        return { a: pos(s), f: pos(e) }
      }
      const ann = () => {
        a.ed.input.lastSel = at(a, 0, changed)
        a.ed.changeCase()
        a.ed.input.lastSel = at(a, a0, a1)
        a.ed.insertText('A')
      }
      const bob = () => {
        b.ed.input.lastSel = at(b, b0, b1)
        if (replaces) b.ed.insertText('A')
        else b.ed.deleteSelection()
      }
      if (first === 'Ann') {
        ann()
        bob()
      } else {
        bob()
        ann()
      }
      expect(await shows()).toEqual(['abc', 'def'])
      a.ed.review(false, true)
      expect(await shows()).toEqual(['abc', 'def'])
    })
})

test.each([0, 2])('Undo of a change of case keeps supplementary letters whole, Bob deletes to offset %i of the second paragraph', async (end) => {
  // letters with their changes, however a saved file cuts them into runs
  const letters = (blocks: Block[]) =>
    blocks.map((p) => {
      if (p.t !== 'p') return []
      return p.runs.flatMap((r) => (r.t === 'text' ? [...r.text].map((ch) => ch + ':' + (r.tc?.k ?? '')) : []))
    })
  const broken = (blocks: Block[]) => blocks.flatMap((p) => (p.t === 'p' ? p.runs.filter((r) => r.t === 'text' && !whole(r.text)) : []))
  const { a, b, shows } = await docxRoom(para('𐐨𐐩𐐪') + para('😀😁x𐐨'), (blocks) => ({ letters: letters(blocks), broken: broken(blocks).length }))
  a.ed.author = () => 'Ann'
  b.ed.author = () => 'Bob'
  a.ed.setTracking(true)
  b.ed.setTracking(true)
  await shows()
  const len = (c: typeof a, pa: string) => plen(c.ed.para(pa)!.runs as RRun[])

  a.ed.input.lastSel = range('0', 4, '0', 6)
  a.ed.setCase('upper')
  await shows()
  for (let i = 0; i < 2; i++) {
    a.ed.input.lastSel = range('0', 0, '1', len(a, '1'))
    a.ed.changeCase()
  }
  await shows()
  b.ed.input.lastSel = range('0', 6, '1', end)
  b.ed.deleteSelection()
  await shows()

  a.ed.undo()
  await shows()
  for (const c of [a, b]) {
    expect(broken(c.blocks)).toEqual([])
    expect(original(c.blocks)).toEqual(['𐐨𐐩𐐪', '😀😁x𐐨'])
    const xml = await c.xml()
    expect(whole(xml)).toBe(true)
    expect(xml).not.toContain('�')
    expect(xml).toContain('𐐂')
  }
  a.ed.review(false, true)
  await shows()
  for (const c of [a, b]) expect(original(c.blocks)).toEqual(['𐐨𐐩𐐪', '😀😁x𐐨'])
})

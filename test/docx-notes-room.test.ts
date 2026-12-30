/** The room footnotes take at the foot of a page (#158): one rule for the PDF layout and the pages of the view */
import { describe, expect, test } from 'bun:test'
import { FootRoom, unitsBody, type FootPage } from '../src/core/docx/notes-room'

type Page = FootPage & { notes: string[] }
const page = (bottom = 100): Page => ({ top: 0, bottom, notes: [], notesH: 0, carried: false, full: false })
const rules = () => new FootRoom<number, ReturnType<ReturnType<typeof unitsBody>['take']>, Page>(10, (p, part, key) => p.notes.push(`${key} ${part.from}-${part.to}`))
/** a note of `n` lines of 10 px */
const note = (n: number) => unitsBody(Array.from({ length: n + 1 }, (_, i) => i * 10))

describe('FootRoom', () => {
  test('a note that a page can hold goes whole with its line, or not at all', () => {
    const foot = rules()
    const p = page()
    expect(foot.room(p, [note(3)], false)).toEqual({ h: 40 })
    // (the upper half of the separator may be given up)
    expect(foot.fits(p, [note(3)], 65)).toBe(true)
    expect(foot.fits(p, [note(3)], 66)).toBe(false)
    foot.add(p, note(3), 'a', 60)
    expect([p.notes, p.notesH, p.full]).toEqual([['a 0-3'], 40, false])
    // (the next one on the page needs no separator)
    expect(foot.room(p, [note(1)], false)).toEqual({ h: 10 })
  })

  test('one that no page holds starts under its line, fills the page and goes on at the foot of the next ones', () => {
    const foot = rules()
    const first = page()
    const long = note(20)
    expect(foot.room(first, [long], false)).toEqual({ h: 20, last: true })
    expect(foot.fits(first, [long], 99)).toBe(true)
    foot.add(first, long, 'a', 30)
    expect([first.notes, first.full, foot.waiting]).toEqual([['a 0-6'], true, true])
    // (a note called while another goes on waits its turn, and asks for no room)
    expect(foot.room(first, [note(1)], false)).toEqual({ h: 0 })
    foot.add(first, note(1), 'b', 30)
    const second = page()
    foot.open(second)
    expect([second.notes, second.carried, second.full]).toEqual([['a 6-15'], true, true])
    const third = page()
    foot.open(third)
    expect([third.notes, third.full, foot.waiting]).toEqual([['a 15-20', 'b 0-1'], false, false])
  })
})

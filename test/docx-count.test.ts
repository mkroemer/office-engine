import { describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { countWords, tally, uncounted, withNotes, type Count } from '../src/react/docx/count'

describe('Word word count', () => {
  test('each Chinese character counts as a word', () => {
    expect(countWords('中文测试文档')).toBe(6)
  })

  test('Chinese separates Latin runs instead of merging them', () => {
    expect(countWords('中文abc中文')).toBe(5)
    expect(countWords('Revenue grew 24% 中文增长')).toBe(7)
  })

  test('punctuation and full-width spaces are not words', () => {
    expect(countWords('中文，测试。　abc')).toBe(5)
    expect(countWords('')).toBe(0)
    expect(countWords('...  ...')).toBe(2)
  })

  test('supplementary-plane ideographs count once each', () => {
    expect(countWords('𠀀𠀁')).toBe(2)
  })

  test('non-CJK text keeps the old whitespace rule', () => {
    expect(countWords('hello, world')).toBe(2)
    expect(countWords('one\ttwo\nthree')).toBe(3)
  })
})

describe('what stands between two spaces (#411)', () => {
  test('a dash, a sign or a number alone is a word, as in Word; what is not seen is none', () => {
    expect(countWords('alpha — beta - 42 … &')).toBe(7)
    expect(countWords('(one) "two", three!')).toBe(3)
    expect(countWords('a \u200b b \uFFFC c \u00ad')).toBe(3)
    // (the punctuation of ideographs is of none; a sign before them that stands alone is)
    expect(countWords('（中文）：测试。')).toBe(4)
    expect(countWords('— 中文')).toBe(3)
  })
})

describe('the words of a document (#866)', () => {
  const p = (text: string, tc?: 'ins' | 'del') => ({ t: 'p', ps: {}, runs: [{ t: 'text', text, s: {}, ...(tc ? { tc: { k: tc } } : {}) }] }) as unknown as Block
  const tbl = (...cells: Block[][]) => ({ t: 'tbl', rows: [{ cells: cells.map((blocks) => ({ blocks })) }] }) as unknown as Block

  test('paragraphs, tables and tables in them; no tracked deletion, no section break', () => {
    const blocks = [p('one two'), { t: 'sect' } as Block, tbl([p('three')], [p('four five'), tbl([p('six')])]), p('gone now', 'del'), p('seven', 'ins'), p('')]
    expect(tally(blocks, new WeakMap()).words).toBe(7)
    expect(tally([], new WeakMap()).words).toBe(0)
  })

  test('counted again, only what changed is read', () => {
    const known = new WeakMap<Block, Count>()
    let reads = 0
    const watched = (text: string) => {
      const b = p(text) as Block & { runs: unknown }
      const runs = b.runs
      Object.defineProperty(b, 'runs', { get: () => (reads++, runs) })
      return b as Block
    }
    const blocks = Array.from({ length: 50 }, (_, i) => watched(`word ${i}`))
    expect(tally(blocks, known).words).toBe(100)
    const once = reads
    blocks[7] = watched('one two three')
    blocks.splice(20, 1)
    expect(tally(blocks, known).words).toBe(99)
    expect(reads - once).toBe(once / 50)
  })

  test('text boxes, and each note once, wherever it is called (#411)', () => {
    const ref = (id: string) => ({ t: 'ref', text: '1', s: {}, note: ['foot', id] })
    const run = (text: string) => ({ t: 'text', text, s: {} })
    const para = (...runs: object[]) => ({ t: 'p', ps: {}, runs }) as unknown as Block
    const box = (blocks: Block[], more = {}) => ({ t: 'box', w: 9, h: 9, blocks, ...more })
    const blocks = [para(run('body'), ref('2'), run(' '), ref('3')), para(box([para(run('in a box'), ref('2'))])), para(box([p('not seen')], { hidden: true })), para(box([p('gone')], { tc: { k: 'del' } }))]
    const known = new WeakMap<Block, Count>()
    const c = tally(blocks, known)
    expect(c).toEqual({ words: 4, notes: ['foot:2', 'foot:3', 'foot:2'] })
    expect(uncounted(c, undefined)).toEqual(['foot:2', 'foot:3'])
    const notes = { foot: new Map([['2', [p('two words')]], ['9', [p('called nowhere')]]]), end: new Map([['3', [p('an endnote')]]]) }
    expect(uncounted(c, notes)).toEqual(['foot:3'])
    expect(withNotes(c, notes, known)).toBe(6)
  })
})

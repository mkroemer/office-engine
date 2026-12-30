/** Lists that start on a deeper level, or leave one out, in the Markdown download (#858) */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { unitsOfSource } from '../src/core/markdown/held'
import { docxToMarkdown } from '../src/react/file/text'
import { bareDocx, para } from './docx-builder'
import { closeAll, open } from './odt-check'

afterEach(closeAll)

const NUM: Record<string, { n: number; fmt: string }> = { 'a.': { n: 1, fmt: 'lowerLetter' }, 'b.': { n: 2, fmt: 'lowerLetter' }, 'i.': { n: 1, fmt: 'lowerRoman' } }
/** `[2]• x`: an item of the third level with the bullet •; anything else: a paragraph */
const doc = (...lines: string[]) =>
  lines.map((line) => {
    const m = /^\[(\d+)\](\S+) (.*)$/.exec(line)
    return { t: 'p', ps: m ? { indL: 36 * (Number(m[1]) + 1) } : {}, runs: [{ t: 'text', text: m?.[3] ?? line, s: {} }], ...(m ? { marker: { text: m[2], ...(NUM[m[2]] ? { num: NUM[m[2]] } : {}) } } : {}) }
  }) as unknown as Block[]
/** what a reader of Markdown sees: how many lists are around each, bullet or number, its text */
const read = (md: string) => unitsOfSource(md).units.map((u) => (u.k === 'text' ? `${u.depth}${u.list === 2 ? ` ${u.num}.` : u.list ? ' •' : ''} ${u.runs.map((r) => r.t).join('')}` : u.k))

describe('the download', () => {
  for (const [name, lines, want, seen] of [
    ['the list of the issue', ['Notes', '[2]• first', '[2]• second', 'Next'], 'Notes\n\n- first\n- second\n\nNext\n', ['0 Notes', '1 • first', '1 • second', '0 Next']],
    ['the items below are indented from there', ['[2]• a', '[3]• b', '[4]• c', '[2]• d'], '- a\n   - b\n      - c\n- d\n', ['1 • a', '2 • b', '3 • c', '1 • d']],
    ['one further out after it stands beside it, and has its own below', ['[2]• a', '[1]• b', '[2]• c', '[0]• d', '[1]• e'], '- a\n- b\n   - c\n- d\n   - e\n', ['1 • a', '1 • b', '2 • c', '1 • d', '2 • e']],
    ['a level left out under an item', ['[0]• a', '[2]• b', '[2]• c', '[1]• d', '[3]• e'], '- a\n   - b\n   - c\n   - d\n      - e\n', ['1 • a', '2 • b', '2 • c', '2 • d', '3 • e']],
    ['after a paragraph the list starts anew', ['[0]• a', 'text', '[3]• b'], '- a\n\ntext\n\n- b\n', ['1 • a', '0 text', '1 • b']],
    ['numbers of two levels at one place: each shows its own', ['[2]1. a', '[2]2. b', '[1]1. c', '[1]2. d'], '1. a\n2. b\n\n1) c\n2) d\n', ['1 1. a', '1 2. b', '1 1. c', '1 2. d']],
    ['numbers under a level left out', ['[0]1. a', '[2]1. b', '[2]2. c', '[0]2. d'], '1. a\n   1. b\n   2. c\n2. d\n', ['1 1. a', '2 1. b', '2 2. c', '1 2. d']],
    ['letters where a reader numbers in digits: as text', ['[1]a. x', '[1]b. y'], '- a. x\n- b. y\n', ['1 • a. x', '1 • b. y']],
    ['letters and roman numerals under numbers, as before', ['[0]1. x', '[1]a. y', '[2]i. z'], '1. x\n   1. y\n      1. z\n', ['1 1. x', '2 1. y', '3 1. z']],
    ['three levels, as before', ['[0]• a', '[1]• b', '[2]• c', '[0]• d'], '- a\n   - b\n      - c\n- d\n', ['1 • a', '2 • b', '3 • c', '1 • d']],
  ] as const)
    test(name, () => {
      const md = docxToMarkdown(doc(...lines))
      expect([md, read(md)]).toEqual([want, [...seen]])
    })

  test('a Word file with a list moved to the third level', async () => {
    const lvl = [0, 1, 2].map((l) => `<w:lvl w:ilvl="${l}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:pPr><w:ind w:left="${720 * (l + 1)}" w:hanging="360"/></w:pPr></w:lvl>`).join('')
    const parts = { files: { 'word/numbering.xml': `<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0">${lvl}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>` }, rels: '<Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>', types: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>' }
    const third = '<w:numPr><w:ilvl w:val="2"/><w:numId w:val="1"/></w:numPr>'
    const d = await open(await bareDocx(para('Notes') + para('first point', third) + para('second point', third) + para('Next paragraph.'), parts), {}, 'x.docx')
    expect(docxToMarkdown(d.st.blocks)).toBe('Notes\n\n- first point\n- second point\n\nNext paragraph.\n')
  })
})

test('lists at random: every item is an item to a reader, with its number, no deeper than it was', () => {
  let seed = 5
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  for (let i = 0; i < 3000; i++) {
    const counts: number[] = []
    const kind = rnd(3)
    const lines = Array.from({ length: 1 + rnd(8) }, (_, k) => {
      if (!rnd(7)) return ((counts.length = 0), `text ${k}`)
      const depth = rnd(5)
      counts.length = Math.min(counts.length, depth + 1)
      counts[depth] = (counts[depth] ?? 0) + 1
      return `[${depth}]${kind ? '•' : `${counts[depth]}.`} item ${k}`
    })
    const md = docxToMarkdown(doc(...lines))
    // (the items around each: those of a lower level since the last text)
    const around: number[] = []
    const want = lines.map((line) => {
      const m = /^\[(\d)\](\S+) (.*)$/.exec(line)
      if (!m) return ((around.length = 0), `0 ${line}`)
      while (around.length && around[around.length - 1] >= Number(m[1])) around.pop()
      return `${around.push(Number(m[1]))} ${m[2]} ${m[3]}`
    })
    expect([lines, md, read(md)]).toEqual([lines, md, want])
  }
})

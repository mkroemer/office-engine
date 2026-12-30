/** Raised and lowered text in Markdown: the download writes `<sup>` and `<sub>`, a `.md` file is read and saved with them (#629) */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { key, unitsOfDoc, unitsOfSource } from '../src/core/markdown/held'
import { saveMarkdown } from '../src/core/markdown/save'
import { opInsert } from '../src/react/edit/input'
import { docxToMarkdown } from '../src/react/file/text'
import { bareDocx } from './docx-builder'
import { closeAll, type Doc, open } from './odt-check'

afterEach(closeAll)

type Look = { b?: boolean; i?: boolean; strike?: boolean; va?: 'sup' | 'sub'; font?: string }
const p = (...runs: [string, Look?][]): Block => ({ t: 'p', ps: {}, runs: runs.map(([text, s = {}]) => ({ t: 'text', text, s })) }) as unknown as Block
const md = (...runs: [string, Look?][]) => docxToMarkdown([p(...runs)]).trimEnd()
const SUP = { va: 'sup' } as const
const SUB = { va: 'sub' } as const
const read = async (text: string) => open(new Blob([text]), {}, 'x.md')
/** the text with what is raised in ^…^ and what is lowered in _…_ */
const shown = (d: Doc) => d.st.blocks.map((b) => (b.t === 'p' ? b.runs : []).map((r) => (r.t !== 'text' ? r.t : r.s.va === 'sup' ? `^${r.text}^` : r.s.va === 'sub' ? `_${r.text}_` : r.text)).join('')).join(' / ')

describe('the download', () => {
  for (const [name, runs, want] of [
    ['the numbers of the issue', [['Area: 120 m'], ['2', SUP], [', water: H'], ['2', SUB], ['O, speed: 3×10'], ['8', SUP], [' m/s.']], 'Area: 120 m<sup>2</sup>, water: H<sub>2</sub>O, speed: 3×10<sup>8</sup> m/s.'],
    ['spaces stand outside, a space alone is text', [['a'], [' 2 ', SUP], ['b'], [' ', SUB], ['c']], 'a <sup>2</sup> b c'],
    ['bold and italic inside, bold around it', [['m', { b: true }], ['2', { b: true, ...SUP }], ['n', { i: true, ...SUB }], ['x']], '**m**<sup>**2**</sup><sub>*n*</sub>x'],
    ['code, struck out, and markup in it', [['a'], ['x_', { font: 'Courier New', ...SUP }], ['(b)', { strike: true, ...SUB }], ['*<', SUP]], 'a<sup>`x_`</sup><sub>~~(b)~~</sub><sup>\\*\\<</sup>'],
    ['two raised runs alike are one', [['a'], ['1', { ...SUP }], ['0', { ...SUP }]], 'a<sup>10</sup>'],
    ['first in a line, and over a break', [['a\nb', SUP], ['c']], '<sup>a</sup>  \n<sup>b</sup>c'],
  ] as [string, [string, Look?][], string][])
    test(name, () => {
      expect(md(...runs)).toBe(want)
    })
  test('of a Word file, which opens again as it was', async () => {
    const r = (t: string, va = '') => `<w:r>${va ? `<w:rPr><w:vertAlign w:val="${va}"/></w:rPr>` : ''}<w:t xml:space="preserve">${t}</w:t></w:r>`
    const d = await open(await bareDocx(`<w:p>${r('Area: 120 m')}${r('2', 'superscript')}${r(', water: H')}${r('2', 'subscript')}${r('O', 'baseline')}</w:p>`), {}, 'x.docx')
    const text = docxToMarkdown(d.st.blocks)
    expect(text).toBe('Area: 120 m<sup>2</sup>, water: H<sub>2</sub>O\n')
    expect(shown(await read(text))).toBe('Area: 120 m^2^, water: H_2_O')
  })
})

describe('a Markdown file', () => {
  for (const [name, text, want] of [
    ['both, in a sentence, a heading, an item', '# E = mc<sup>2</sup>\n\n- H<sub>2</sub>O\n\nx<sup>a b</sup>\n', 'E = mc^2^ / H_2_O / x^a b^'],
    ['formatting in it and around it', '**m<sup>2</sup>** x<sup>*a*b</sup>\n', 'm^2^ x^a^^b^'],
    ['one in the other: the inner one', 'x<sup>a<sub>b</sub>c</sup>\n', 'x^a^_b_^c^'],
    ['no other end, no start, another case, attributes: as typed', 'a<sup>b\n\na</sub>b\n\na<SUP>b</SUP>\n\na<sup id="1">b</sup>\n', 'a<sup>b / a</sub>b / a<SUP>b</SUP> / a<sup id="1">b</sup>'],
    ['escaped and in code: text', 'a\\<sup>b</sup> `c<sup>2</sup>`\n', 'a<sup>b</sup> c<sup>2</sup>'],
  ] as const)
    test(`shows ${name}`, async () => expect(shown(await read(text))).toBe(want))

  const edited = async (text: string, edit: (d: Doc) => void | Promise<void>) => {
    const d = await read(text)
    await edit(d)
    await d.settle()
    const out = saveMarkdown((await d.client.call('plain.source')) as string, d.st.blocks)
    expect(shown(await read(out.text))).toBe(shown(d))
    return out
  }
  const at = (pa: string, o: number) => ({ a: { pa, o }, f: { pa, o } })
  const look = (pa: string, from: number, to: number, set: Pick<Look, 'va'>, d: Doc) => {
    d.ed.input.sel = () => ({ a: { pa, o: from }, f: { pa, o: to } })
    d.ed.format(set, { va: set.va ?? 'baseline' })
  }
  const FILE = 'Area: 120 m<sup>2</sup>, water: H<sub>2</sub>O and x2\n\nlast\n'

  test('saved after typing beside one and in one: the tags stay, and nothing is said to be lost', async () => {
    expect(await edited(FILE, (d) => opInsert(d.ed, at('0', 6), 'about '))).toEqual({ text: FILE.replace('120', 'about 120'), lost: [] })
    expect(await edited(FILE, (d) => opInsert(d.ed, at('0', 12), '3'))).toEqual({ text: FILE.replace('m<sup>2', 'm<sup>23'), lost: [] })
    expect(await edited(FILE, (d) => opInsert(d.ed, at('1', 4), '!'))).toEqual({ text: FILE.replace('last', 'last!'), lost: [] })
  })
  test('raised by the button, and set back', async () => {
    const all = FILE.split('\n')[0].replace(/<[^>]*>/g, '')
    const x2 = all.indexOf('x2') + 1
    expect(await edited(FILE, (d) => look('0', x2, x2 + 1, SUP, d))).toEqual({ text: FILE.replace('x2', 'x<sup>2</sup>'), lost: [] })
    expect(await edited(FILE, (d) => look('0', 11, 12, { va: undefined }, d))).toEqual({ text: FILE.replace('m<sup>2</sup>', 'm2'), lost: [] })
    expect(await edited('| a | b2 |\n|---|---|\n| c | d2 |\n\nx\n', async (d) => look('0.1.1.0', 1, 2, SUB, d))).toEqual({ text: '| a | b2 |\n|---|---|\n| c | d<sub>2</sub> |\n\nx\n', lost: [] })
  })
  test('tags typed as text are text', async () => {
    expect((await edited(FILE, (d) => opInsert(d.ed, at('1', 4), ' <sup>1</sup>'))).text).toContain('last \\<sup\\>1\\</sup\\>')
  })
  test('in a block of HTML too', async () => {
    const out = await edited('<div>\nalpha 2\n</div>\n', (d) => look('0', 12, 13, SUP, d))
    expect(out).toEqual({ text: '<div>\nalpha <sup>2</sup>\n</div>\n', lost: [] })
  })
})

test('paragraphs at random, written and read back: the same looks on the same text', async () => {
  let seed = 11
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  const pick = <T>(a: T[]) => a[rnd(a.length)]
  for (let i = 0; i < 1500; i++) {
    const runs = Array.from({ length: 1 + rnd(5) }, (): [string, Look] => [
      pick(['a', '2', 'b c', '(d)', ' e', 'f ', '*', '<sup>', '。', '-', '1.', '&lt;', '!', '_g']),
      pick<Look>([{}, {}, { b: true }, { i: true }, SUP, SUB, SUP, SUB, { b: true, ...SUP }, { i: true, ...SUB }, { strike: true, ...SUP }, { font: 'Courier New', ...SUB }]),
    ])
    const doc = [p(...runs)]
    const want = unitsOfDoc(doc).map((u) => key(u))
    if (!want.length || !(doc[0] as Paragraph).runs.some((r) => 'text' in r && r.text!.trim())) continue
    for (const text of [docxToMarkdown(doc), saveMarkdown('', doc).text]) expect([text, unitsOfSource(text).units.map((u) => key(u))]).toEqual([text, want])
  }
})

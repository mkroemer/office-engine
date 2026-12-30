/** Change case, the Shift+F3 of Word and PowerPoint (#444) */
import { expect, test } from 'bun:test'
import { nextCase, recase, wordAt, type LetterCase } from '../src/react/edit/letter-case'
import type { RRun, Sel } from '../src/react/edit/rich'
import { textCommand } from '../src/react/edit/text-keys'
import { bareDocx, para, table } from './docx-builder'
import { docxRoom } from './docx-room'
import { load, textOf } from './docx-table-harness'

const t = (text: string, more: object = {}) => ({ t: 'text', text, s: {}, ...more }) as unknown as RRun
const all = (runs: RRun[], to: LetterCase, lang?: string) => recase(runs, 0, Infinity, to, () => lang).runs.map((r) => (r as { text: string }).text).join('|')
const range = (a: string, o: number, f: string, e: number): Sel => ({ a: { pa: a, o }, f: { pa: f, o: e } })

test('the key goes lower, Each Word, UPPER; mixed text to capitals; no letters, nothing', () => {
  expect(['hello world', 'Hello World', 'HELLO WORLD', 'Hello world', 'hELLO', 'A', '12 %', '中文'].map(nextCase)).toEqual(['title', 'upper', 'lower', 'upper', 'upper', 'lower', undefined, undefined])
})

test.each([
  ['words with apostrophes and hyphens', "don't e-MAIL 3RD", 'title', undefined, "Don't E-Mail 3rd"],
  ['sharp s', 'straße', 'upper', undefined, 'STRASSE'],
  ['Turkish i', 'ılık İzmir', 'upper', 'tr-TR', 'ILIK İZMİR'],
  ['Turkish I', 'ILIK İZMİR', 'title', 'tr', 'Ilık İzmir'],
  ['not Turkish', 'ILIK', 'lower', 'en-US', 'ilik'],
  ['Greek final sigma', 'ΟΔΟΣ ΟΔΟΣ', 'lower', undefined, 'οδος οδος'],
  ['a digraph has a title case', 'ǆ ǈ', 'title', undefined, 'ǅ ǈ'],
  ['Dutch ij', 'ijsberg', 'title', 'nl-NL', 'IJsberg'],
  ['Georgian has none for a title', 'აბგ', 'title', undefined, 'აბგ'],
  ['a tag no browser knows', 'abc', 'upper', 'not a tag', 'ABC'],
] as const)('%s', (_, text, to, lang, want) => {
  expect(all([t(text)], to, lang)).toBe(want)
})

test('runs keep what they are; a word goes over runs, marks and struck text; what is computed stays', () => {
  const bold = { s: { b: true } }
  expect(all([t('hel'), t('lo wor', bold), t('ld')], 'title')).toBe('Hel|lo Wor|ld')
  expect(all([t('ΟΔΟ'), t('Σ', bold), t('ΟΣ', { s: { i: true } })], 'lower')).toBe('οδο|σ|ος')
  const mark = { t: 'shape', w: 0, h: 0 } as unknown as RRun
  const gone = t('XX', { tc: { k: 'del' } })
  const out = recase([t('hel'), mark, gone, t('lo')], 0, 8, 'title', () => undefined)
  expect(out.runs.map((r) => (r as { text?: string }).text ?? '·')).toEqual(['Hel', '·', 'XX', 'lo'])
  const field = { t: 'field', text: 'page' } as unknown as RRun
  expect(recase([t('a'), field], 0, 9, 'upper', () => undefined).runs[1]).toBe(field)
  expect(wordAt([t('one tw'), t('o three')], 5)).toEqual([4, 7])
  expect(wordAt([t('one two')], 3)).toEqual([0, 3])
  expect(wordAt([t('one  two')], 4)).toBeUndefined()
})

test('Shift+F3 alone', () => {
  const k = (mods: string) => textCommand({ key: 'F3', code: 'F3', shiftKey: mods.includes('shift'), ctrlKey: mods.includes('ctrl'), altKey: mods.includes('alt'), metaKey: mods.includes('meta') })
  expect(['shift', '', 'shift ctrl', 'shift alt', 'shift meta'].map(k)).toEqual(['case', undefined, undefined, undefined, undefined])
})

const run = (text: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
const body =
  `<w:p>${run('hello ')}${run('wo', '<w:b/>')}${run('rld again')}</w:p>` +
  `<w:p>${run('ılık ', '<w:lang w:val="tr-TR"/>')}${run('straße')}</w:p>` +
  table([['aa', 'bb']])

test('in a document: the word at the caret, then the selection; looks stay, saved, one step each, repeated', async () => {
  const d = await load(await bareDocx(body))
  const texts = () => d.blocks.slice(0, 2).map(textOf)
  d.ed.input.lastSel = range('0', 8, '0', 8)
  d.ed.changeCase()
  expect(texts()[0]).toBe('hello World again')
  d.ed.input.lastSel = range('0', 0, '1', 11)
  d.ed.changeCase()
  await d.settle()
  // (mixed: capitals; each run by its own language, and the text longer)
  expect(texts()).toEqual(['HELLO WORLD AGAIN', 'ILIK STRASSE'])
  expect(d.ed.pendingSel?.f.o).toBe(12)
  const again = await d.reopen()
  expect(again.blocks.slice(0, 2).map(textOf)).toEqual(texts())
  expect((again.blocks[0] as { runs: { text: string; s: { b?: boolean } }[] }).runs.map((r) => [r.text, !!r.s.b])).toEqual([['HELLO ', false], ['WO', true], ['RLD AGAIN', false]])
  again.close()
  d.ed.undo()
  expect(texts()).toEqual(['hello World again', 'ılık straße'])
  d.ed.redo()
  expect(texts()).toEqual(['HELLO WORLD AGAIN', 'ILIK STRASSE'])
  d.ed.input.lastSel = range('2.0.0.0', 0, '2.0.1.0', 2)
  d.ed.again()
  expect(d.ed.para('2.0.0.0')!.runs.map((r) => (r as { text: string }).text)).toEqual(['AA'])
  d.close()
})

test('suggesting: what was there is struck out and the new text inserted, and either can be taken', async () => {
  for (const accept of [true, false]) {
    const d = await load(await bareDocx(para('hello world')))
    d.ed.setTracking(true)
    d.ed.input.lastSel = range('0', 0, '0', 11)
    d.ed.changeCase()
    const marks = () => d.ed.para('0')!.runs.map((r) => [(r as { text: string }).text, (r as { tc?: { k: string } }).tc?.k])
    expect(marks().filter((x) => x[1]).map((x) => x[1]).sort()).toEqual(['del', 'del', 'ins', 'ins'])
    d.ed.review(accept, true)
    expect(textOf(d.ed.para('0'))).toBe(accept ? 'Hello World' : 'hello world')
    d.close()
  }
})

test('in a room both copies end alike, and Undo takes it back', async () => {
  const shape = (blocks: import('../src/core/docx/types').Block[]) => blocks.map(textOf)
  const { a, shows } = await docxRoom(body, shape)
  a.ed.input.lastSel = range('1', 0, '1', 11)
  a.ed.changeCase()
  expect(((await shows()) as string[])[1]).toBe('Ilık Straße')
  a.ed.undo()
  expect(((await shows()) as string[])[1]).toBe('ılık straße')
})

// ----------------------------------------------------------------------------------------------- with Track changes on

const wr = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`
const by = 'w:author="Other" w:date="2026-01-01T00:00:00Z"'
const deleted = (text: string, id: number) => `<w:del w:id="${id}" ${by}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`
const inserted = (text: string, id: number) => `<w:ins w:id="${id}" ${by}>${wr(text)}</w:ins>`
const PAGE = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>7</w:t></w:r></w:fldSimple>'
const NOTE = '<w:r><w:footnoteReference w:id="1"/></w:r>'
const p = (...xs: string[]) => `<w:p>${xs.join('')}</w:p>`

type Loaded = Awaited<ReturnType<typeof load>>
/** what a paragraph reads and holds, in order; its changes left out */
const content = (d: Loaded, pa: string) => d.ed.para(pa)!.runs.map((r) => (r.t === 'text' ? r.text : `<${r.t}>`)).join('')
const looks = (d: Loaded, pa: string) =>
  d.ed.para(pa)!.runs.flatMap((r) => (r.t === 'text' ? [...r.text].map(() => `${!!r.s?.b}${!!r.s?.i}`) : [`<${r.t}>`])).join()

/** `presses` of the key over `sel` while suggesting, then every change rejected, or accepted, against the document as it was */
async function suggested(body: string, pas: string[], sel: Sel | null, presses: number, own?: string) {
  const src = await bareDocx(body)
  for (const accept of [false, true]) {
    const [d, was] = [await load(src), await load(src)]
    for (const x of [d, was]) {
      x.ed.setTracking(true)
      // (the author's own insertion, not yet accepted)
      if (own) x.ed.replace([pas[0]], [{ ...x.ed.para(pas[0])!, runs: [...x.ed.para(pas[0])!.runs, t(own) as never] }], range(pas[0], 0, pas[0], 0))
    }
    let at = sel ?? range(pas[0], 0, pas[pas.length - 1], 1000)
    for (let i = 0; i < presses; i++) {
      d.ed.input.lastSel = at
      d.ed.changeCase()
      await d.settle()
      at = d.ed.pendingSel ?? at
    }
    d.ed.review(accept, true)
    was.ed.review(accept, true)
    await d.settle()
    await was.settle()
    if (accept) {
      // (the same presses on the text as it reads, with no change tracked)
      was.ed.setTracking(false)
      for (let i = 0; i < presses; i++) {
        was.ed.input.lastSel = sel ?? range(pas[0], 0, pas[pas.length - 1], 1000)
        was.ed.changeCase()
        await was.settle()
      }
    }
    for (const pa of pas) {
      const want = content(was, pa)
      expect([accept, pa, content(d, pa)]).toEqual([accept, pa, want])
      expect([accept, pa, looks(d, pa)]).toEqual([accept, pa, looks(was, pa)])
    }
    d.close()
    was.close()
  }
}

test.each([
  ['plain text', p(wr('hello world')), ['0']],
  ['a deletion of another author', p(wr('one '), deleted('OLD ', 1), wr('two'), PAGE, wr(' three')), ['0']],
  ['an insertion of another author', p(wr('one '), inserted('new words ', 1), wr('two')), ['0']],
  ['a field and a footnote reference', p(wr('one '), PAGE, wr(' two three'), NOTE, wr(' four')), ['0']],
  ['several formats in one word', p(wr('hel'), wr('lo wo', '<w:b/>'), wr('rld', '<w:i/>')), ['0']],
  ['several paragraphs', p(wr('first one')) + p(wr('second one')) + p(wr('third')), ['0', '1', '2']],
  ['cells', table([['ab cd', 'ef'], ['gh', 'ij kl']]) + p(wr('end')), ['0.0.0.0', '0.0.1.0', '0.1.0.0', '0.1.1.0']],
] as const)('suggesting, %s: Reject all gives what was there, Accept all the new case', async (_, body, pas) => {
  for (const presses of [1, 2, 3]) await suggested(body, [...pas], null, presses)
})

test('suggesting, the author’s own insertion is changed where it is, and a second press piles nothing up', async () => {
  for (const presses of [1, 2, 3]) await suggested(p(wr('before ')), ['0'], null, presses, 'mine here')
  const d = await load(await bareDocx(p(wr(''))))
  d.ed.setTracking(true)
  d.ed.replace(['0'], [{ ...d.ed.para('0')!, runs: [t('my words') as never] }], range('0', 0, '0', 0))
  d.ed.input.lastSel = range('0', 0, '0', 8)
  d.ed.changeCase()
  expect(d.ed.para('0')!.runs.map((r) => [(r as { text: string }).text, (r as { tc?: { k: string } }).tc?.k])).toEqual([['My Words', 'ins']])
  d.close()
  const e = await load(await bareDocx(p(wr('hello'))))
  e.ed.setTracking(true)
  for (let i = 0, at = range('0', 0, '0', 5); i < 5; i++, at = e.ed.pendingSel!) {
    e.ed.input.lastSel = at
    e.ed.changeCase()
  }
  expect(e.ed.para('0')!.runs.length).toBe(2)
  // (one press, one step of Undo)
  for (let i = 0; i < 5; i++) e.ed.undo()
  expect(content(e, '0')).toBe('hello')
  e.close()
})

test('suggesting, random paragraphs', async () => {
  let seed = 7
  const rand = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  const word = () => ['alpha', 'Beta', 'GAMMA', 'd', 'x-y', 'don\'t', 'ǅ', 'straße', 'ΟΔΟΣ'][rand(9)]
  const text = () => Array.from({ length: 1 + rand(3) }, word).join(' ') + (rand(2) ? ' ' : '')
  for (let round = 0; round < 25; round++) {
    let id = 1
    const parts = Array.from({ length: 2 + rand(6) }, () => [() => wr(text()), () => wr(text(), '<w:b/>'), () => deleted(text(), id++), () => inserted(text(), id++), () => PAGE, () => NOTE][rand(6)]())
    await suggested(p(wr(text()), ...parts), ['0'], null, 1 + rand(3))
  }
}, 120000)

test('in a room, what another types or deletes between the words meanwhile stays as they did it', async () => {
  const shape = (b: any[]) => b.map((p) => p.runs.map((r: { text?: string; t: string }) => r.text ?? r.t).join(''))
  for (const [other, want] of [
    [(x: any) => x.ed.insertText(' NEW'), 'One Two NEW Three Four Five'],
    [(x: any) => x.ed.deleteSelection(), 'One Two ThreeFour Five'],
  ] as const) {
    const { a, b, shows } = await docxRoom(para('one two three four five'), shape)
    a.ed.input.lastSel = range('0', 0, '0', 23)
    a.ed.changeCase()
    b.ed.input.lastSel = want.includes('NEW') ? range('0', 7, '0', 7) : range('0', 8, '0', 14)
    other(b)
    expect(await shows()).toEqual([want])
  }
})

test('suggesting in a room: typing behind and between the words meanwhile stays, and Undo takes back the rest', async () => {
  const shape = (b: any[]) => b.map((p) => [true, false].map((accept) => p.runs.filter((r: any) => r.tc?.k !== (accept ? 'del' : 'ins')).map((r: any) => r.text).join('')))
  for (const tracked of [false, true])
    for (const at of [7, 8]) {
      const { a, b, shows } = await docxRoom(para('one two three four five'), shape)
      a.ed.setTracking(tracked)
      a.ed.input.lastSel = range('0', 0, '0', 23)
      a.ed.changeCase()
      b.ed.input.lastSel = range('0', at, '0', at)
      b.ed.insertText('zz')
      const put = (s: string) => s.slice(0, at) + 'zz' + s.slice(at)
      const got = (await shows()) as string[][]
      expect(got[0][0]).toBe(put('One Two Three Four Five'))
      a.ed.undo()
      // (what a reject gives: in a room, Undo of a tracked change leaves the struck text struck, as of one typed over)
      expect(((await shows()) as string[][])[0][1]).toBe(put('one two three four five'))
    }
})

// (what is removed outright by a tracked deletion: a field, hidden text)
const FIELD = '<w:fldSimple w:instr=" AUTHOR "><w:r><w:t>me</w:t></w:r></w:fldSimple>'
const HIDDEN = (text: string) => run(text, '<w:vanish/>')
/** what a paragraph reads with every tracked change rejected, or accepted */
const read = (runs: RRun[], accept: boolean) =>
  runs
    .filter((r) => {
      const tc = (r as { tc?: { k: string; ins?: object } }).tc
      return !tc || (accept ? tc.k !== 'del' : tc.k !== 'ins' && !tc.ins)
    })
    .map((r) => (r.t === 'text' ? r.text : '·'))
    .join('')

test.each([
  ['a field and words', FIELD + run('one two'), 0, 4, 'one two', 'One Two'],
  ['a field and a letter', FIELD + run('x fin'), 0, 2, 'x fin', 'X Fin'],
  ['a field between words', run('go ') + FIELD + run('xa fin'), 0, 5, 'go xa fin', 'GoXa Fin'],
  ['a tab and hidden text', '<w:r><w:tab/></w:r>' + HIDDEN('hid ') + run('x fin'), 0, 6, '\tx fin', 'XFin'],
  ['a field and all the text', FIELD + run('one two'), 0, 8, 'one two', 'OneTwo'],
])('suggesting in a room, deleted meanwhile with %s: no letter comes that was not there', async (_, xml, from, to, rejected, accepted) => {
  for (const first of ['Ann', 'Bob'])
    for (const then of ['reject', 'accept', 'undo']) {
      const { a, b, shows } = await docxRoom(p(xml), marked)
      a.ed.setTracking(true)
      b.ed.setTracking(true)
      const ann = () => ((a.ed.input.lastSel = range('0', 0, '0', 30)), a.ed.changeCase())
      const bob = () => ((b.ed.input.lastSel = range('0', from, '0', to)), b.ed.deleteSelection())
      if (first === 'Ann') (ann(), bob())
      else (bob(), ann())
      await shows()
      if (then === 'undo') a.ed.undo()
      else a.ed.review(then === 'accept', true)
      const got = (await shows()) as unknown as RRun[]
      // (Undo leaves the struck text struck, in a room: what a reject gives is what was there)
      expect([first, then, read(got, then === 'accept')]).toEqual([first, then, then === 'accept' ? accepted : rejected])
    }
})

/** the runs of a paragraph, as far as two copies are to agree on them */
const marked = (blocks: unknown[]) => (blocks[0] as { runs: { t: string; text?: string; tc?: { k: string; ins?: object } }[] }).runs.map((r) => ({ t: r.t, text: r.text, tc: r.tc && { k: r.tc.k, ...(r.tc.ins ? { ins: r.tc.ins } : {}) } }))

test.each([false, true])('in a room, Undo takes back every word that stands as it left it, wherever others typed (suggesting: %p)', async (tracked) => {
  const words = ['one', 'two', 'three', 'four', 'five']
  // (where Bob types: behind so many words)
  for (const places of [[0, 5], [0, 2, 5], [1, 3], [0, 1, 2, 3, 4, 5]]) {
    const { a, b, shows } = await docxRoom(para(words.join(' ')), marked)
    a.ed.setTracking(tracked)
    a.ed.input.lastSel = range('0', 0, '0', 23)
    a.ed.changeCase()
    await shows()
    let want = words.join(' ')
    // (from the last place on, each sent by itself)
    for (const n of [...places].reverse()) {
      const at = words.slice(0, n).join(' ').length
      // (with the struck words and the new ones, each word is there twice)
      const there = tracked ? words.slice(0, n).map((w) => w + w).join(' ').length : at
      b.ed.input.lastSel = range('0', there, '0', there)
      b.ed.insertText('~')
      want = want.slice(0, at) + '~' + want.slice(at)
      await shows()
    }
    a.ed.undo()
    expect([places, read((await shows()) as unknown as RRun[], false)]).toEqual([places, want])
    if (tracked) continue
    a.ed.redo()
    expect(read((await shows()) as unknown as RRun[], true)).toBe(want.replace(/\b[a-z]/g, (c) => c.toUpperCase()))
  }
})

test('suggesting in a room, random: over fields and hidden text, what is typed or struck meanwhile brings no letter that was not there', async () => {
  for (let seed = 1; seed <= 60; seed++) {
    let n = seed * 7919
    const rand = (m: number) => (n = (n * 48271) % 2147483647) % m
    const some = () => Array.from({ length: 1 + rand(3) }, () => ['one', 'two', 'x', 'fin', 'ab'][rand(5)]).join(' ') + (rand(2) ? ' ' : '')
    // (hidden text in a letter of its own, to be told from the rest)
    const xml = Array.from({ length: 2 + rand(4) }, () => [() => run(some()), () => run(some(), '<w:b/>'), () => FIELD, () => HIDDEN('qq '), () => '<w:r><w:tab/></w:r>'][rand(5)]()).join('') + run(some())
    const letters = (runs: RRun[], accept: boolean) => read(runs, accept).replace(/[^a-z]|q/gi, '')
    const { a, b, shows } = await docxRoom(p(xml), marked)
    const was = letters((await shows()) as unknown as RRun[], false)
    a.ed.setTracking(true)
    b.ed.setTracking(true)
    await shows()
    const length = (a.ed.para('0')!.runs as RRun[]).reduce((sum: number, r) => sum + (r.t === 'text' ? (r as { text: string }).text.length : 1), 0)
    const from = rand(length)
    const to = from + 1 + rand(length - from)
    const ann = () => ((a.ed.input.lastSel = range('0', 0, '0', length)), a.ed.changeCase())
    const bob = () => ((b.ed.input.lastSel = range('0', from, '0', to)), b.ed.deleteSelection())
    if (rand(2)) (ann(), bob())
    else (bob(), ann())
    const both = (await shows()) as unknown as RRun[]
    expect([seed, letters(both, false)]).toEqual([seed, was])
    if (rand(2)) {
      a.ed.undo()
      expect([seed, letters((await shows()) as unknown as RRun[], false)]).toEqual([seed, was])
    } else {
      // (not what an accept gives: a tracked deletion over what goes outright is sent as one replacement that puts the
      // rest back, and a mark made on that rest meanwhile is lost with it)
      a.ed.review(false, true)
      expect([seed, letters((await shows()) as unknown as RRun[], false)]).toEqual([seed, was])
    }
  }
}, 60000)

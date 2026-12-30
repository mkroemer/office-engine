/** A tracked move is one change, reviewed as one (#601) */
import { describe, expect, test } from 'bun:test'
import { caret, load, textOf } from './docx-table-harness'
import { docxRoom } from './docx-room'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import type { Block } from '../src/core/docx/types'
import type { Sel } from '../src/react/edit/rich'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { moveGroups } from '../src/core/docx/moves'
import { bareDocx } from './docx-builder'
import { problems } from './docx-valid'

const AT = 'w:author="Alice" w:date="2026-12-24T09:00:00Z"'
const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const para = (t: string) => `<w:p>${run(t)}</w:p>`
let id = 9
/** a paragraph that is one half of a move, as Word writes it */
const half = (dir: 'From' | 'To', text: string, name = 'move1') => {
  const [mark, range, change] = [++id, ++id, ++id]
  return `<w:p><w:pPr><w:rPr><w:move${dir} w:id="${mark}" ${AT}/></w:rPr></w:pPr><w:move${dir}RangeStart w:id="${range}" ${AT} w:name="${name}"/><w:move${dir} w:id="${change}" ${AT}>${run(text)}</w:move${dir}></w:p><w:move${dir}RangeEnd w:id="${range}"/>`
}
const CLAUSE = para('One') + half('From', 'Clause two') + para('Three') + half('To', 'Clause two') + para('Last')

const open = async (body: string) => load(await bareDocx(body))
type Doc = Awaited<ReturnType<typeof open>>
/** each paragraph, those of cells too, with what is inserted in `+…+` and what is deleted in `-…-`, `¶+` / `¶-` for its mark */
const marked = (blocks: Block[]): string[] =>
  blocks.flatMap((b) => {
    if (b.t === 'tbl') return b.rows.flatMap((r) => r.cells.flatMap((c) => marked(c.blocks)))
    if (b.t !== 'p') return []
    const sign = (k?: string) => (k === 'ins' ? '+' : k === 'del' ? '-' : '')
    return [b.runs.map((r) => sign(r.tc?.k) + textOf({ ...b, runs: [r] }) + sign(r.tc?.k)).join('') + (b.end ? `¶${sign(b.end.k)}` : '')]
  })
const said = (d: Doc) => marked(d.blocks)
const select = (d: Doc, sel: Sel) => {
  d.ed.input.lastSel = sel
  d.ed.input.sel = () => sel
}
/** reviews at the caret in the block `pa`, then saves: what is left, shown and in the file */
async function review(d: Doc, pa: string, accept: boolean, all = false) {
  select(d, caret(pa, 2))
  const n = d.ed.review(accept, all)
  await d.settle()
  return n
}
const MOVES = /<w:move(From|To)(Range(Start|End))?[ />]/g
const saved = async (d: Doc) => {
  const xml = await d.xml()
  // (a move left as the file has it keeps the w:t Word writes in moveFrom; nothing else may be amiss)
  expect(problems(xml).filter((x) => x !== 'w:t in a deletion' || !xml.includes('<w:moveFrom'))).toEqual([])
  const again = await d.reopen()
  const paras = said(again)
  again.close()
  return { xml, paras }
}
const ACCEPTED = ['One', 'Three', 'Clause two', 'Last']
const REJECTED = ['One', 'Clause two', 'Three', 'Last']
const AS_IS = ['One', '-Clause two-¶-', 'Three', '+Clause two+¶+', 'Last']

describe('the rows of #601', () => {
  for (const [at, place] of [['1', 'old'], ['3', 'new']])
    for (const accept of [true, false])
      test(`${accept ? 'Accept' : 'Reject'} in the ${place} place settles the whole move, and ${accept ? 'Reject' : 'Accept'} all then changes nothing`, async () => {
        const d = await open(CLAUSE)
        expect(await review(d, at, accept)).toBeGreaterThan(0)
        const want = accept ? ACCEPTED : REJECTED
        expect(said(d)).toEqual(want)
        expect(await review(d, at, !accept, true)).toBe(0)
        const file = await saved(d)
        expect(file.paras).toEqual(want)
        // neither a move nor the ranges of one are left
        expect(file.xml.match(MOVES)).toBeNull()
        d.close()
      })
})

describe('a move reviewed', () => {
  const AUTHOR = AT
  /** a range of `name`, around `body` */
  const range = (dir: 'From' | 'To', name: string, body: string) => {
    const n = ++id
    return `<w:move${dir}RangeStart w:id="${n}" ${AUTHOR} w:name="${name}"/>${body}<w:move${dir}RangeEnd w:id="${n}"/>`
  }
  const moved = (dir: 'From' | 'To', text: string) => `<w:move${dir} w:id="${++id}" ${AUTHOR}>${run(text)}</w:move${dir}>`
  const del = (text: string) => `<w:del w:id="${++id}" ${AUTHOR}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`
  const ins = (body: string) => `<w:ins w:id="${++id}" ${AUTHOR}>${body}</w:ins>`
  const p = (...x: string[]) => `<w:p>${x.join('')}</w:p>`
  const cell = (x: string) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${x}</w:tc>`
  const tbl = (...cells: string[]) => `<w:tbl><w:tblPr/><w:tblGrid>${cells.map(() => '<w:gridCol w:w="4000"/>').join('')}</w:tblGrid><w:tr>${cells.map(cell).join('')}</w:tr></w:tbl>`

  /** reviews at `sel`, and what is shown and saved then */
  async function after(body: string, sel: Sel, accept: boolean, all = false) {
    const d = await open(body)
    select(d, sel)
    const n = d.ed.review(accept, all)
    await d.settle()
    const shown = said(d)
    const file = await saved(d)
    expect(file.paras).toEqual(shown)
    const held = d.ed.moveHeld
    d.close()
    return { n, held, shown, ranges: file.xml.match(/<w:move(From|To)Range(Start|End)[ />]/g)?.length ?? 0, xml: file.xml }
  }

  test('a part of one half selected: the whole move, over several runs and paragraphs, within paragraphs too', async () => {
    const body =
      p(run('a '), range('From', 'm', moved('From', 'first ') + moved('From', 'second')), run(' b')) +
      p(run('c '), range('To', 'm', moved('To', 'first ') + moved('To', 'second')), run(' d'))
    for (const [accept, want] of [[true, ['a  b', 'c first second d']], [false, ['a first second b', 'c  d']]] as const) {
      const r = await after(body, { a: { pa: '1', o: 3 }, f: { pa: '1', o: 5 } }, accept)
      expect(r.shown).toEqual([...want])
      expect(r.ranges).toBe(0)
    }
  })

  test('a range that begins in one paragraph and ends in another', async () => {
    const n = ++id
    const m = ++id
    const mark = (dir: 'From' | 'To') => `<w:pPr><w:rPr><w:move${dir} w:id="${++id}" ${AT}/></w:rPr></w:pPr>`
    const body =
      p(mark('From'), `<w:moveFromRangeStart w:id="${n}" ${AT} w:name="m"/>`, moved('From', 'A')) + p(moved('From', 'B'), `<w:moveFromRangeEnd w:id="${n}"/>`, run(' stays')) + p(run('mid')) +
      p(mark('To'), `<w:moveToRangeStart w:id="${m}" ${AT} w:name="m"/>`, moved('To', 'A')) + p(moved('To', 'B'), `<w:moveToRangeEnd w:id="${m}"/>`, run(' end'))
    expect((await after(body, caret('0', 0), true)).shown).toEqual([' stays', 'mid', 'A', 'B end'])
    const no = await after(body, caret('3', 0), false)
    expect(no.shown).toEqual(['A', 'B stays', 'mid', ' end'])
    expect(no.ranges).toBe(0)
  })

  test('one half in a table cell', async () => {
    const body = p(range('From', 'm', moved('From', 'Clause')), run('.')) + tbl(p(range('To', 'm', moved('To', 'Clause'))), p(run('x')))
    expect((await after(body, caret('1.0.0.0', 2), false)).shown).toEqual(['Clause.', '', 'x'])
    expect((await after(body, caret('0', 2), true)).shown).toEqual(['.', 'Clause', 'x'])
  })

  test('two moves: one is reviewed, the other stays as it is', async () => {
    const one = p(range('From', 'm1', moved('From', 'A'))) + p(range('To', 'm1', moved('To', 'A')))
    const two = p(range('From', 'm2', moved('From', 'B'))) + p(range('To', 'm2', moved('To', 'B')))
    const r = await after(one + two, caret('1', 0), true)
    expect(r.shown).toEqual(['', 'A', '-B-', '+B+'])
    expect(r.ranges).toBe(4)
  })

  test('a name used for two moves: both are settled, and no text is lost or doubled', async () => {
    const one = p(range('From', 'm', moved('From', 'A'))) + p(range('To', 'm', moved('To', 'A')))
    const two = p(range('From', 'm', moved('From', 'B'))) + p(range('To', 'm', moved('To', 'B')))
    expect((await after(one + two, caret('1', 0), true)).shown).toEqual(['', 'A', '', 'B'])
    expect((await after(one + two, caret('2', 0), false)).shown).toEqual(['A', '', 'B', ''])
  })

  test('text deleted inside moved text', async () => {
    const body = p(range('From', 'm', moved('From', 'one two'))) + p(range('To', 'm', moved('To', 'one ') + `<w:moveTo w:id="${++id}" ${AT}>${del('two')}</w:moveTo>`))
    // the move accepted: the deletion inside it is still to be reviewed
    expect((await after(body, caret('0', 1), true)).shown).toEqual(['', 'one -two-'])
    // rejected: the text goes from the new place, the deletion with it
    expect((await after(body, caret('0', 1), false)).shown).toEqual(['one two', ''])
    // the deletion accepted says nothing of the move; rejected, it takes the text out, and the move goes back
    expect((await after(body, caret('1', 6), true)).shown).toEqual(['-one two-', '+one +'])
    const no = await after(body, caret('1', 6), false)
    expect(no.shown.join('|').replaceAll('|', '')).toContain('one two')
    expect(no.shown.join('').match(/two/g)).toHaveLength(1)
  })

  test("someone's insertion that was moved stays their insertion where the move is rejected to", async () => {
    const body = p(range('From', 'm', ins(moved('From', 'new')))) + p(range('To', 'm', moved('To', 'new')))
    expect((await after(body, caret('1', 1), false)).shown).toEqual(['+new+', ''])
    expect((await after(body, caret('1', 1), true)).shown).toEqual(['', 'new'])
    expect((await after(body, caret('1', 1), false, true)).shown).toEqual(['', ''])
  })

  test('a half that is missing is a plain deletion or insertion', async () => {
    const lone = p(run('a'), range('From', 'gone', moved('From', 'B') ), moved('From', 'C'), run('d'))
    const r = await after(lone, caret('0', 2), false)
    expect(r.shown).toEqual(['aBCd'])
    // no range at all, on both sides: nothing ties them
    const bare = p(moved('From', 'A')) + p(moved('To', 'A'))
    expect((await after(bare, caret('1', 0), true)).shown).toEqual(['-A-', 'A'])
    // the one half stays as the file had it where nothing of it is reviewed
    const kept = await after(p(range('From', 'gone', moved('From', 'B'))) + p(run('x'), del('y')), caret('1', 2), true)
    expect(kept.ranges).toBe(2)
    expect(kept.shown).toEqual(['-B-', 'x'])
  })

  test('a half in a place that cannot be reviewed: neither half is, and it says so', async () => {
    const body = p(range('From', 'm', moved('From', 'Clause'))) + tbl(tbl(p(range('To', 'm', moved('To', 'Clause')))) + p()) + p(run('x'), del('y'))
    const one = await after(body, caret('0', 2), true)
    expect(one).toMatchObject({ n: 0, held: true })
    const all = await after(body, caret('0', 0), true, true)
    expect(all).toMatchObject({ n: 1, held: true })
    expect(all.shown[0]).toBe('-Clause-')
    expect(all.ranges).toBe(4)
  })

  test('while the document is still being read, no move is reviewed', async () => {
    const d = await open(CLAUSE)
    d.ed.moves = undefined
    expect(await review(d, '1', true, true)).toBe(0)
    expect(d.ed.moveHeld).toBe(true)
    expect(said(d)).toEqual(AS_IS)
    d.close()
  })

  test('one step to undo and to redo, the caret staying where it was', async () => {
    const d = await open(CLAUSE)
    await review(d, '3', false)
    expect(said(d)).toEqual(REJECTED)
    // (the destination is gone: before 'Last', not up at the source)
    expect(d.ed.pendingSel?.a.pa).toBe('3')
    d.ed.undo()
    await d.settle()
    expect(said(d)).toEqual(AS_IS)
    expect((await saved(d)).xml.match(MOVES)).toHaveLength(8)
    d.ed.redo()
    await d.settle()
    expect((await saved(d)).paras).toEqual(REJECTED)
    d.close()
  })

  test('a half deleted with changes not tracked: what is left is saved as a plain change, without ranges', async () => {
    for (const [pa, tag, left] of [['1', 'ins', ['One', '', 'Three', '+Clause two+¶+', 'Last']], ['3', 'del', ['One', '-Clause two-¶-', 'Three', '', 'Last']]] as const) {
      const d = await open(CLAUSE)
      const at = Number(pa)
      d.ed.replace([pa], [{ ...(d.blocks[at] as Extract<Block, { t: 'p' }>), runs: [], end: undefined, edited: true }], caret(pa))
      await d.settle()
      const file = await saved(d)
      expect(file.xml.match(MOVES)).toBeNull()
      expect(file.xml).toContain(`<w:${tag} `)
      if (tag === 'del') expect(file.xml).toContain('<w:delText')
      expect(file.paras).toEqual([...left])
      d.close()
    }
  })

  test('a move not reviewed stays one through edits around it and inside it, and is reviewed as one after saving', async () => {
    const line = (dir: 'From' | 'To') => p(run('a '), range(dir, 'm', moved(dir, 'Clause')), run(' b'))
    const d = await open(line('From') + line('To'))
    for (const [pa, at] of [['0', 0], ['0', 10], ['1', 5]] as const) {
      const now = d.blocks[Number(pa)] as Extract<Block, { t: 'p' }>
      let o = 0
      const runs = now.runs.map((r) => {
        const x = r as Extract<typeof r, { t: 'text' }>
        const from = o
        o += x.text.length
        return at >= from && at <= o ? { ...x, text: x.text.slice(0, at - from) + 'Z' + x.text.slice(at - from) } : x
      })
      d.ed.replace([pa], [{ ...now, runs, edited: true }], caret(pa))
      await d.settle()
    }
    const again = await d.reopen()
    expect((await again.xml()).match(/<w:move(From|To)Range(Start|End)[ />]/g)).toHaveLength(4)
    expect(await review(again, '1', true)).toBeGreaterThan(0)
    expect(said(again).join('|')).not.toContain('Claus')
    expect((await saved(again)).xml.match(MOVES)).toBeNull()
    again.close()
    d.close()
  })

  test('the time it takes grows with the text, not with its square', async () => {
    const time = async (n: number) => {
      let body = ''
      for (let i = 0; i < n; i++) body += p(range('From', `n${i}`, moved('From', 'a'))) + p(range('To', `n${i}`, moved('To', 'a')))
      const d = await open(body)
      const t = performance.now()
      d.ed.review(true, true)
      await d.settle()
      await d.save()
      const took = performance.now() - t
      d.close()
      return took
    }
    await time(100)
    const small = await time(300)
    expect(await time(1200)).toBeLessThan(small * 12 + 200)
  }, 60000)
})

describe('in a room', () => {
  const at = (pa: string, o: number): Sel => caret(pa, o)
  for (const accept of [true, false])
    test(`a move ${accept ? 'accepted' : 'rejected'} while the other types in the other half`, async () => {
      const { a, b, shows } = await docxRoom(CLAUSE, marked)
      // Bob types in the half Ann does not press in
      select(a as never, at(accept ? '1' : '3', 2))
      select(b as never, at(accept ? '3' : '1', 2))
      expect(a.ed.review(accept)).toBeGreaterThan(0)
      b.ed.replace([accept ? '3' : '1'], [typed(b.blocks[accept ? 3 : 1])], b.ed.input.sel()!)
      const now = (await shows()) as string[]
      const clause = now.filter((t) => t.includes('use'))
      expect(clause).toHaveLength(1)
      expect(clause[0]).toContain('NEW')
      // settled with its move, though somebody typed in it meanwhile
      expect(clause[0]).not.toMatch(/^[+-]/)
    })

  test('one undo in a room puts both halves back, on both copies', async () => {
    const { a, shows } = await docxRoom(CLAUSE, marked)
    select(a as never, at('1', 2))
    a.ed.review(true)
    expect(await shows()).toEqual(ACCEPTED)
    a.ed.undo()
    expect(await shows()).toEqual(AS_IS)
  })

  test('a copy that takes tracked changes only makes the review of another, and none of its own', async () => {
    const { a, b, shows } = await docxRoom(CLAUSE, marked)
    b.ed.tracksOnly = b.ed.tracking = true
    let refused = 0
    b.ed.onRefused = () => refused++
    select(b as never, at('1', 2))
    expect(b.ed.review(true)).toBe(0)
    expect(await shows()).toEqual(AS_IS)
    select(a as never, at('1', 2))
    a.ed.review(true)
    expect(await shows()).toEqual(ACCEPTED)
    a.ed.undo()
    expect(await shows()).toEqual(AS_IS)
    // (said once, for the one asked for there)
    expect(refused).toBe(1)
  })

  test('the marks stay until the room has answered, and Undo pressed before that takes the review back', async () => {
    const { a, b, shows } = await docxRoom(CLAUSE, marked)
    select(a as never, at('1', 2))
    select(b as never, at('3', 2))
    a.ed.review(true)
    expect(said(a)).toEqual(AS_IS)
    b.ed.review(false, true)
    a.ed.undo()
    // (the undo that waited is made just after the answer)
    await Bun.sleep(20)
    // (Bob's Accept all came after Ann's review and before the undo: it did nothing to the move)
    expect(await shows()).toEqual(AS_IS)
  })

  test('what is typed while a review waits is undone first, then the review', async () => {
    const { a, shows } = await docxRoom(CLAUSE, marked)
    select(a as never, at('1', 2))
    a.ed.review(true)
    opInsert(a.ed, at('4', 4), '!')
    a.ed.undo()
    a.ed.undo()
    // (the undo that waited is made just after the answer)
    await Bun.sleep(20)
    expect(await shows()).toEqual(AS_IS)
  })

  // (the review comes before them in the room's order, though its answer comes after: they are undone first)
  for (const [name, act] of [
    ['Enter after the move', (d: Doc) => opEnter(d.ed, caret('4', 2))],
    ['Enter between the halves', (d: Doc) => opEnter(d.ed, caret('2', 2))],
    ['a join', (d: Doc) => opBackspace(d.ed, caret('4', 0))],
    ['typing and Enter', (d: Doc) => (opInsert(d.ed, caret('4', 2), '!'), opEnter(d.ed, caret('4', 3)))],
  ] as const)
    for (const accept of [true, false])
      test(`${name} while ${accept ? 'Accept' : 'Reject'} waits keeps its undo steps`, async () => {
        const { a, shows } = await docxRoom(CLAUSE, marked)
        select(a as never, at('1', 2))
        a.ed.review(accept)
        act(a)
        await shows()
        a.ed.undo()
        if (name === 'typing and Enter') a.ed.undo()
        await Bun.sleep(5)
        expect(await shows()).toEqual(accept ? ACCEPTED : REJECTED)
        a.ed.undo()
        await Bun.sleep(5)
        expect(await shows()).toEqual(AS_IS)
      })

  for (const accept of [true, false])
    test(`undo of typing in a moved paragraph, made without having seen the move ${accept ? 'accepted' : 'rejected'}, does not bring half of it back`, async () => {
      const { a, b, shows } = await docxRoom(CLAUSE, marked)
      // the half the review takes away is not the one typed in
      const i = accept ? 3 : 1
      opInsert(b.ed, at(String(i), 6), 'XY')
      await shows()
      select(a as never, at(String(i), 2))
      a.ed.review(accept)
      b.ed.undo()
      expect(await shows()).toEqual(accept ? ACCEPTED : REJECTED)
    })

  // (the other joins the paragraphs the accepted move stood between, so the review's undo is refused and the typing's is
  // next: the paragraph comes back as the file has it but for its marks, and written as the file has it would get them)
  test('typing undone behind a review whose own undo is refused does not bring its marks back', async () => {
    const { a, b, shows } = await docxRoom(CLAUSE, marked)
    opInsert(a.ed, at('3', 0), 'XY')
    await shows()
    select(a as never, at('3', 4))
    a.ed.review(true)
    await shows()
    opBackspace(b.ed, at('1', 0))
    await shows()
    a.ed.undo()
    await shows()
    a.ed.undo()
    expect(await shows()).toEqual(['OneThree', 'Clause two', 'Last'])
  })

  // (the other joins the new place of one move to the paragraph with the other's old place; the reviewer's own join,
  // made while the review waits, then refuses the undo of the second move. The first has text in the same paragraph:
  // taking the refused one's steps back writes that paragraph as it was, so the first is refused with it)
  test('the undo of a review of two moves with text in one paragraph refuses both or neither', async () => {
    const half = (dir: 'From' | 'To', name: string, n: number, text: string) => `<w:move${dir}RangeStart w:id="${n}" ${AT} w:name="${name}"/><w:move${dir} w:id="${n + 1}" ${AT}>${run(text)}</w:move${dir}><w:move${dir}RangeEnd w:id="${n}"/>`
    const whole = (dir: 'From' | 'To', n: number) => `<w:p><w:pPr><w:rPr><w:move${dir} w:id="${n + 2}" ${AT}/></w:rPr></w:pPr><w:move${dir}RangeStart w:id="${n}" ${AT} w:name="one"/><w:move${dir} w:id="${n + 1}" ${AT}>${run('first')}</w:move${dir}></w:p><w:move${dir}RangeEnd w:id="${n}"/>`
    const body = `${para('zero')}${whole('From', 80)}${para('one two')}<w:p>${run('left ')}${half('From', 'two', 90, 'second')}${run(' right')}</w:p>${whole('To', 84)}${para('mid')}<w:p>${run('here ')}${half('To', 'two', 94, 'second')}${run(' there')}</w:p>${para('tail')}`
    const { a, b, shows } = await docxRoom(body, marked)
    opBackspace(b.ed, at('4', 0))
    select(a as never, at('1', 1))
    a.ed.review(true, true)
    a.ed.undo()
    opBackspace(a.ed, at('7', 0))
    await Bun.sleep(20)
    const now = ((await shows()) as string[]).join('|')
    for (const word of ['first', 'second']) expect([word, now.includes(`-${word}-`)]).toEqual([word, now.includes(`+${word}+`)])
  })

  test('a review that is not one a client makes is refused, and changes nothing anywhere', async () => {
    const { a, shows } = await docxRoom(CLAUSE, marked)
    const bad = [
      { t: 'review', moves: 5, accept: true },
      { t: 'review', moves: [null], accept: true },
      { t: 'review', moves: ['move1'], accept: 'yes' },
      { t: 'review', moves: ['nobody'], accept: true, rec: 'x', settled: 7 },
    ]
    for (const op of bad) void a.collab.session.submit(op as never).catch(() => {})
    expect(await shows()).toEqual(AS_IS)
    expect(a.collab.status).toBe('live')
  })

  // one half in a table cell, or both inside a line with other text: the same holds
  const cellHalf = `<w:p>${run('One')}</w:p>${half('From', 'Clause two')}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${half('To', 'Clause two')}<w:p>${run('cell')}</w:p></w:tc></w:tr></w:tbl><w:p>${run('Last')}</w:p>`
  const inLine = ['From', 'To'].map((dir, i) => `<w:p>${run(`${i} `)}<w:move${dir}RangeStart w:id="${90 + i}" ${AT} w:name="n"/><w:move${dir} w:id="${92 + i}" ${AT}>${run('Clause two')}</w:move${dir}><w:move${dir}RangeEnd w:id="${90 + i}"/>${run(' end')}</w:p>`).join('')
  for (const [name, body, places] of [['a half in a table cell', cellHalf, ['1', '2.0.0.0']], ['halves within lines', inLine, ['0', '1']]] as const)
    for (const first of [true, false])
      test(`${name}, ${first ? 'accepted and rejected' : 'rejected and accepted'} at once: the clause is there once`, async () => {
        const { a, b, shows } = await docxRoom(body, marked)
        select(a as never, at(places[0], 3))
        select(b as never, at(places[1], 3))
        a.ed.review(first)
        b.ed.review(!first)
        const now = (await shows()) as string[]
        expect(now.join('|').match(/Clause two/g)).toHaveLength(1)
        expect(now.join('|')).not.toContain('-Clause')
      })

  for (const [first, second] of [[true, true], [false, false], [true, false], [false, true]])
    test(`both review it at once: ${first ? 'accept' : 'reject'} and ${second ? 'accept' : 'reject'}`, async () => {
      const { a, b, shows } = await docxRoom(CLAUSE, marked)
      select(a as never, at('1', 2))
      select(b as never, at('3', 2))
      a.ed.review(first)
      b.ed.review(second)
      // the review sequenced first holds, on both copies: the clause is there once
      expect(await shows()).toEqual(first ? ACCEPTED : REJECTED)
      // and the one whose review was not made has nothing to undo into a second clause, or into none
      b.ed.undo()
      expect(((await shows()) as string[]).join('').match(/Clause two/g)).toHaveLength(1)
      b.ed.redo()
      expect(((await shows()) as string[]).join('').match(/Clause two/g)).toHaveLength(1)
    })
})

describe('two reviews of one move at once', () => {
  const half1 = (dir: 'From' | 'To', i: number) => `<w:p>${run(`L${i} `)}<w:move${dir}RangeStart w:id="${90 + i}" ${AT} w:name="n"/><w:move${dir} w:id="${95 + i}" ${AT}>${run('Clause two')}</w:move${dir}><w:move${dir}RangeEnd w:id="${90 + i}"/>${run(' end')}</w:p>`
  const BODY = para('zero') + half1('From', 1) + para('mid') + half1('To', 3) + para('tail')
  const at = (pa: string, o: number): Sel => caret(pa, o)
  // what the other goes on to do with the line of their half, before the first review reaches them
  const acts: Record<string, (d: Doc, i: number) => void> = {
    type: (d, i) => opInsert(d.ed, at(String(i), 5), 'XY'),
    'Enter': (d, i) => opEnter(d.ed, at(String(i), 4)),
    'Backspace at its start': (d, i) => opBackspace(d.ed, at(String(i), 0)),
    'deleting into it from the line before': (d, i) => opDelete(d.ed, { a: { pa: String(i - 1), o: 2 }, f: { pa: String(i), o: 2 } }),
  }
  for (const first of [true, false])
    for (const [name, act] of Object.entries(acts))
      test(`${first ? 'accepted, then rejected' : 'rejected, then accepted'}, and ${name}: no text is lost, and Undo and Redo leave the clause once`, async () => {
        const { a, b, shows } = await docxRoom(BODY, marked)
        select(a as never, at('1', 5))
        select(b as never, at('3', 5))
        a.ed.review(first)
        b.ed.review(!first)
        const i = first ? 1 : 3
        select(b as never, at(String(i), 4))
        act(b as never, i)
        const text = async () => ((await shows()) as string[]).join('/')
        let now = await text()
        expect(now.match(/use tw/g)).toHaveLength(1)
        // (what was after the clause in the line it did not move to, or did)
        expect(now.match(/end/g)).toHaveLength(2)
        for (const step of ['undo', 'undo', 'redo', 'redo'] as const) {
          b.ed[step]()
          now = await text()
          expect(now.match(/Cla/g)).toHaveLength(1)
          expect(now).not.toContain('-Cla')
        }
      })

  for (const accept of [true, false])
    test(`undo of a review that met an Enter in one of its paragraphs: both places come back, or neither (${accept ? 'accept' : 'reject'})`, async () => {
      const { a, b, shows } = await docxRoom(CLAUSE, marked)
      const i = accept ? 3 : 1
      select(b as never, at(String(i), 0))
      opEnter(b.ed, at(String(i), 0))
      select(a as never, at(String(i), 2))
      a.ed.review(accept)
      await shows()
      a.ed.undo()
      const now = (await shows()) as string[]
      // as it would be with all accepted, and with all rejected: the clause once in each
      for (const gone of [/-[^-]*-/g, /\+[^+]*\+/g]) expect(now.join('|').replace(gone, '').match(/Clause two/g)).toHaveLength(1)
    })

  test('what else the second one’s command reviewed is reviewed, and undone with it', async () => {
    const { a, b, shows } = await docxRoom(CLAUSE + `<w:p>${run('far')}<w:del w:id="99" ${AT}><w:r><w:delText> GONE</w:delText></w:r></w:del></w:p>`, marked)
    select(a as never, at('1', 2))
    select(b as never, at('3', 2))
    a.ed.review(false)
    b.ed.review(true, true)
    expect(await shows()).toEqual([...REJECTED, 'far'])
    b.ed.undo()
    expect(await shows()).toEqual([...REJECTED, 'far- GONE-'])
  })
})

describe('halves out of reach', () => {
  // *Accept all* / *Reject all* decide in the file what the editor cannot reach: the move still ends as one
  const FROM = `<w:p><w:moveFromRangeStart w:id="82" ${AT} w:name="m"/><w:moveFrom w:id="83" ${AT}><w:r><w:delText>Clause</w:delText></w:r></w:moveFrom><w:moveFromRangeEnd w:id="82"/></w:p>`
  const to = (wrap: (x: string) => string) => `<w:p><w:moveToRangeStart w:id="80" ${AT} w:name="m"/>${wrap(`<w:moveTo w:id="81" ${AT}>${run('Clause')}</w:moveTo>`)}<w:moveToRangeEnd w:id="80"/></w:p>`
  const table = (x: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${x}</w:tc></w:tr></w:tbl>`
  for (const [name, other] of [
    ['a simple field', to((x) => `<w:fldSimple w:instr=" QUOTE ">${x}</w:fldSimple>`)],
    ['ruby', to((x) => `<w:r><w:ruby><w:rubyPr/><w:rt><w:r><w:t>r</w:t></w:r></w:rt><w:rubyBase>${x}</w:rubyBase></w:ruby></w:r>`)],
    ['a table in a table', table(table(to((x) => x)) + '<w:p/>') + para('z')],
    ['a table of contents', `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr><w:sdtContent>${to((x) => x)}</w:sdtContent></w:sdt>` + para('z')],
  ])
    for (const accept of [true, false])
      test(`${accept ? 'Accept all' : 'Reject all'} with a half inside ${name}: the text stands once, and it is one change`, async () => {
        const d = await open(FROM + other)
        expect(await d.ed.reviewAll(accept)).toEqual({ done: 1, left: 0 })
        const xml = await d.xml()
        expect(xml.match(/>Clause</g)).toHaveLength(1)
        expect(xml).not.toMatch(MOVES)
        d.close()
      })

  // (the result of a simple field has its mark in the model: the move is reviewed, and stays as it was when undone)
  for (const accept of [true, false])
    test(`a half inside a simple field: both places are reviewed (${accept ? 'accept' : 'reject'})`, async () => {
      const inside = `<w:p><w:moveToRangeStart w:id="80" ${AT} w:name="m"/><w:fldSimple w:instr=" QUOTE "><w:moveTo w:id="81" ${AT}>${run('Clause')}</w:moveTo></w:fldSimple><w:moveToRangeEnd w:id="80"/></w:p>`
      const d = await open(`<w:p><w:moveFromRangeStart w:id="82" ${AT} w:name="m"/><w:moveFrom w:id="83" ${AT}><w:r><w:delText>Clause</w:delText></w:r></w:moveFrom><w:moveFromRangeEnd w:id="82"/></w:p>` + inside)
      const was = await d.xml()
      expect(await review(d, '0', accept)).toBe(1)
      const now = await d.xml()
      expect(now.match(/>Clause</g)).toHaveLength(1)
      expect(now).not.toMatch(MOVES)
      d.ed.undo()
      await d.settle()
      expect((await d.xml()).match(MOVES)).toEqual(was.match(MOVES))
      d.close()
    })

  // a half the model has no mark for (ruby): the move has two halves in the file, one in sight
  for (const [name, wrap] of [
    ['ruby', (x: string) => `<w:r><w:ruby><w:rubyPr/><w:rt><w:r><w:t>r</w:t></w:r></w:rt><w:rubyBase>${x}</w:rubyBase></w:ruby></w:r>`],
  ] as const)
    test(`a half inside ${name}: neither is reviewed`, async () => {
      const inside = `<w:p><w:moveToRangeStart w:id="80" ${AT} w:name="m"/>${wrap(`<w:moveTo w:id="81" ${AT}>${run('Clause')}</w:moveTo>`)}<w:moveToRangeEnd w:id="80"/></w:p>`
      const d = await open(`<w:p><w:moveFromRangeStart w:id="82" ${AT} w:name="m"/><w:moveFrom w:id="83" ${AT}><w:r><w:delText>Clause</w:delText></w:r></w:moveFrom><w:moveFromRangeEnd w:id="82"/></w:p>` + inside)
      for (const accept of [true, false]) {
        expect(await review(d, '0', accept)).toBe(0)
        expect(d.ed.moveHeld).toBe(true)
      }
      d.close()
    })

  test('the marks of thousands of ranges without an end are read in time that grows with their number', () => {
    const time = (n: number) => {
      const xml = Array.from({ length: n }, (_, i) => `<w:p><w:moveFromRangeStart w:id="${i}" w:name="n${i}"/><w:moveFrom w:id="${n + i}"><w:r><w:t>a</w:t></w:r></w:moveFrom></w:p>`).join('')
      const t = performance.now()
      moveGroups(xml)
      return performance.now() - t
    }
    time(1000)
    const small = time(5000)
    expect(time(20000)).toBeLessThan(small * 12 + 200)
  }, 60000)

  test('a move is one change in the count', async () => {
    const d = await open(CLAUSE)
    expect(d.ed.changeCount()).toBe(1)
    expect(await review(d, '1', true)).toBe(1)
    expect(d.ed.changeCount()).toBe(0)
    expect(await d.ed.reviewAll(true)).toEqual({ done: 0, left: 0 })
    d.close()
  })
})

describe('Accept all and Reject all', () => {
  for (const accept of [true, false]) {
    test(`a move is one change (${accept ? 'accept' : 'reject'})`, async () => {
      const d = await open(CLAUSE)
      expect(await d.ed.reviewAll(accept)).toEqual({ done: 1, left: 0 })
      d.close()
    })

    test(`undo puts back the move, then takes back what was typed in it before (${accept ? 'accept' : 'reject'})`, async () => {
      const { a, shows } = await docxRoom(CLAUSE, marked)
      const was = await shows()
      opInsert(a.ed, caret(accept ? '1' : '3', 2), 'XY')
      const typed = await shows()
      const all = a.ed.reviewAll(accept)
      await shows()
      await all
      for (const then of [typed, was]) {
        a.ed.undo()
        expect(await shows()).toEqual(then as string[])
      }
    })

    test(`${accept ? 'accepted' : 'rejected'} by one while the other decides the opposite at the caret or over all: the text stands once`, async () => {
      for (const other of ['caret', 'all']) {
        const { a, b, shows } = await docxRoom(CLAUSE, marked)
        const first = a.ed.reviewAll(accept)
        select(b as never, caret('1', 2))
        const second = other === 'all' ? b.ed.reviewAll(!accept) : b.ed.review(!accept)
        const now = (await shows()) as string[]
        await Promise.all([first, second])
        expect(now.join('|').match(/Clause two/g)).toHaveLength(1)
      }
    })
  }
})

/** the paragraph with NEW typed after its second character, in the mark of the text there */
describe('moved text split by Enter', () => {
  const inline = (dir: 'From' | 'To', i: number, a: string, b: string) => `<w:p>${run(a)}<w:move${dir}RangeStart w:id="${70 + i}" ${AT} w:name="n"/><w:move${dir} w:id="${75 + i}" ${AT}>${run('JKLMN')}</w:move${dir}><w:move${dir}RangeEnd w:id="${70 + i}"/>${run(b)}</w:p>`
  const BODY = inline('From', 0, 'left ', ' right') + para('mid') + inline('To', 1, 'here ', ' there')
  /** every text once, whether the changes that are left are all accepted or all rejected */
  const once = (paras: string[]) => {
    for (const gone of [/-[^-¶]*-/g, /\+[^+¶]*\+/g]) {
      const left = paras.join('').replace(gone, '')
      for (const c of 'JKLMN') expect([c, left.split(c).length - 1]).toEqual([c, 1])
    }
  }
  const acts: Record<string, (d: Doc, pa: string, a: number) => void> = {
    once: (d, pa, a) => opEnter(d.ed, caret(pa, a + 2)),
    'twice': (d, pa, a) => {
      opEnter(d.ed, caret(pa, a + 2))
      opEnter(d.ed, caret(String(Number(pa) + 1), 1))
    },
    'at its start': (d, pa, a) => opEnter(d.ed, caret(pa, a)),
    'and the first part deleted': (d, pa, a) => {
      opEnter(d.ed, caret(pa, a + 2))
      opDelete(d.ed, { a: { pa, o: a }, f: { pa, o: a + 2 } })
    },
  }
  for (const [name, act] of Object.entries(acts))
    for (const [place, pa, a] of [['source', '0', 5], ['destination', '2', 5]] as const)
      for (const accept of [true, false])
        test(`${name}, at the ${place}: saved inside its range, and ${accept ? 'accepting' : 'rejecting'} the move after opening again takes all of it`, async () => {
          const d = await open(BODY)
          act(d, pa, a)
          await d.settle()
          const file = await d.xml()
          expect(problems(file).filter((x) => x !== 'w:t in a deletion')).toEqual([])
          // one range a name at each end, as before
          expect(file.match(/<w:move(From|To)RangeStart /g)).toHaveLength(2)
          const again = await d.reopen()
          const at = said(again).findIndex((t) => t.includes('left'))
          // reviewed in the half that was not touched
          const other = place === 'source' ? said(again).findIndex((t) => t.includes('here')) : at
          select(again, caret(String(other), 6))
          expect(again.ed.review(accept)).toBeGreaterThan(0)
          await again.settle()
          expect(said(again).join('')).not.toMatch(/[-+]/)
          d.close()
          again.close()
        })

  test('a part of moved text cut and put elsewhere, changes not tracked, is no part of the move', async () => {
    const d = await open(BODY + para('end'))
    const data = new Map<string, string>()
    const dt = { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
    const part: Sel = { a: { pa: '2', o: 5 }, f: { pa: '2', o: 7 } }
    select(d, part)
    d.ed.copy(part, dt, true)
    opDelete(d.ed, part)
    d.ed.pasteRich(caret('3', 3), dt)
    await d.settle()
    expect(said(d)[3]).toBe('end+JK+')
    // the move rejected: what was taken out of it stays where it was put
    select(d, caret('0', 6))
    d.ed.review(false)
    await d.settle()
    expect(said(d)).toEqual(['left JKLMN right', 'mid', 'here  there', 'end+JK+'])
    once((await saved(d)).paras.slice(0, 3))
    d.close()
  })
})

function typed(block: Block) {
  const p = block as Extract<Block, { t: 'p' }>
  const r = p.runs[0] as Extract<(typeof p.runs)[number], { t: 'text' }>
  return { ...p, runs: [{ ...r, text: r.text.slice(0, 2) + 'NEW' + r.text.slice(2) }, ...p.runs.slice(1)], edited: true }
}

describe('the number Accept all and Reject all tell: what was pending before and is not after', () => {
  const at = (name: string) => {
    const range = (dir: 'From' | 'To', sign: string) => {
      const [r, c] = [++id, ++id]
      return `<w:p><w:move${dir}RangeStart w:id="${r}" ${AT} w:name="${name}"/><w:move${dir} w:id="${c}" ${AT}>${run('CL')}</w:move${dir}><w:move${dir}RangeEnd w:id="${r}"/>${run(sign)}</w:p>`
    }
    return range('From', '.') + range('To', '!')
  }
  const table = (x: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${x}</w:tc></w:tr></w:tbl>`
  const deep = (x: string) => table(table(x) + '<w:p/>')
  const added = `<w:p><w:ins w:id="901" ${AT}>${run('x')}</w:ins></w:p>`
  for (const [name, body, caretFirst, done] of [
    ['both places in a table inside a table', deep(at('a')) + para('z'), [], 1],
    ['two such moves', deep(at('a') + at('b')) + para('z'), [], 2],
    ['a move in the body and one in a table inside a table', at('a') + deep(at('b')) + para('z'), [], 2],
    ['three moves, two accepted at the caret already, and an insertion out of reach', at('a') + at('b') + at('c') + deep(added) + para('z'), ['0', '2'], 2],
  ] as [string, string, string[], number][]) {
    for (const accept of [true, false]) {
      test(`${name} (${accept ? 'accept' : 'reject'})`, async () => {
        const d = await open(body)
        for (const pa of caretFirst) expect(await review(d, pa, true)).toBe(1)
        expect(await d.ed.reviewAll(accept)).toEqual({ done, left: 0 })
        d.close()
      })

      test(`${name}, in a room (${accept ? 'accept' : 'reject'})`, async () => {
        const { a, shows } = await docxRoom(body, marked)
        for (const pa of caretFirst) {
          select(a as never, caret(pa, 1))
          a.ed.review(true)
          await shows()
        }
        const all = a.ed.reviewAll(accept)
        await shows()
        expect(await all).toEqual({ done, left: 0 })
      })
    }
  }

  test('opposite commands given at once: the move is in the number of who was first alone, and the other is told', async () => {
    const { a, b, shows } = await docxRoom(CLAUSE, marked)
    let lost = 0
    for (const c of [a, b]) c.ed.onMoveLost = () => lost++
    const soFar: number[] = []
    const all = [a.ed.reviewAll(true, (n) => soFar.push(n)), b.ed.reviewAll(false, (n) => soFar.push(n))]
    await shows()
    const told = await Promise.all(all)
    expect(told.map((x) => x.done).sort()).toEqual([0, 1])
    expect(told.filter((x) => x.lost === 1)).toHaveLength(1)
    expect(lost).toBe(1)
    // (what was told before the room answered did not have the move either)
    expect(soFar).toEqual([0, 0])
  })

  test('offline, what was done without the moves is told at once; closed before the room answers, a move is not in the number', async () => {
    const x = await open(CLAUSE + `<w:p><w:ins w:id="900" ${AT}>${run('NEW')}</w:ins></w:p>`)
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st } as any)
    const line = new MemoryTransport(new CollabHub(), () => 0)
    const collab = startCollab(x.client, { transport: line, room: 'd', user: { name: 'Ann' } })
    for (let i = 0; collab.status !== 'live' && i < 1000; i++) await new Promise((r) => setTimeout(r, 1))
    line.drop()
    const soFar: number[] = []
    const all = x.ed.reviewAll(true, (n) => soFar.push(n))
    for (let i = 0; !soFar.length && i < 1000; i++) await new Promise((r) => setTimeout(r, 1))
    expect(soFar).toEqual([1])
    collab.close()
    expect(await all).toEqual({ done: 1, left: 1 })
    x.close()
  })
})

test('a review of a selection leaves a paragraph with nothing to decide written as it was', async () => {
  const d = await open(`<w:p><w:ins w:id="902" ${AT}>${run('new')}</w:ins></w:p><w:p><w:bookmarkStart w:id="1" w:name="b"/>${run('one ')}${run('two')}<w:bookmarkEnd w:id="1"/>${run(' three')}</w:p>`)
  select(d, { a: { pa: '0', o: 0 }, f: { pa: '1', o: 1 } })
  expect(d.ed.review(true)).toBe(1)
  await d.settle()
  expect(await d.xml()).toContain(`${run('one ')}${run('two')}<w:bookmarkEnd`)
  d.close()
})

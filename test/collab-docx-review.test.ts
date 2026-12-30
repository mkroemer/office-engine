/** Changes accepted or rejected while somebody else types in the same paragraphs (#666) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { reviewCuts, reviewSteps } from '../src/collab/docx-review'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, Paragraph } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, table } from './docx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}
async function join(hub: CollabHub, name: string, src: Blob) {
  const x = await load(src)
  registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
  const wire = { ms: 1 }
  return { ...x, name, wire, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => wire.ms), room: 'd', user: { name } }) }
}
type Copy = Awaited<ReturnType<typeof join>>

async function settle(cs: Copy[]) {
  let quiet = 0
  for (let i = 0; i < 800; i++) {
    await sleep(2)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    quiet = cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1 ? quiet + 1 : 0
    if (quiet > 1) return
  }
  throw new Error('did not settle')
}

/** the paragraphs as text, a run marked as inserted in `+…+`, as deleted in `-…-` */
const said = (blocks: Block[]): string[] =>
  blocks.map((b) => (b.t === 'p' ? b.runs.map((r) => [r.tc?.k === 'ins' ? '+' : r.tc?.k === 'del' ? '-' : '', runsText([r] as RRun[])]).map(([m, t]) => m + t + m).join('').replaceAll('++', '').replaceAll('--', '') : `[${b.t}]`))
const at = (p: number, o: number, q = p, e = o): Sel => ({ a: { pa: String(p), o }, f: { pa: String(q), o: e } })

let id = 0
const run = (text: string, look = '') => `<w:r>${look && `<w:rPr>${look}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`
const mark = (k: 'ins' | 'del') => `<w:${k} w:id="${++id}" w:author="Ann" w:date="2025-01-01T00:00:00Z"`
const ins = (text: string, look = '') => `${mark('ins')}>${run(text, look)}</w:ins>`
const gone = (text: string, look = '') => `${mark('del')}>${run(text, look).replaceAll('w:t>', 'w:delText>').replace('<w:t ', '<w:delText ')}</w:del>`
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`
/** a paragraph whose mark is a tracked change */
const pm = (k: 'ins' | 'del', ...runs: string[]) => `<w:p><w:pPr><w:rPr>${mark(k)}/></w:rPr></w:pPr>${runs.join('')}</w:p>`

const ONE = p(run('One '), ins('two three four'), gone(' old'), run(' five'))

async function room(body: string, fn: (ann: Copy, bob: Copy) => Promise<void>) {
  const hub = new CollabHub()
  const src = await bareDocx(body)
  const cs = [await join(hub, 'Ann', src), await join(hub, 'Bob', src)]
  try {
    await settle(cs)
    await fn(cs[0], cs[1])
  } finally {
    for (const c of cs) {
      c.collab.close()
      c.client.destroy()
    }
  }
}
async function same(cs: Copy[], want: string[]) {
  const digests: unknown[] = []
  for (const c of cs) {
    expect(said(c.st.blocks)).toEqual(want)
    const again = await load(await c.client.call('save'))
    expect(said(again.st.blocks)).toEqual(want)
    again.client.destroy()
    digests.push(await c.client.direct('collab.digest'))
  }
  expect(digests[0]).toBe(digests[1])
}

type Step = (c: Copy) => void
const review = (accept: boolean): Step => (c) => void c.ed.review(accept, true)
const some = (accept: boolean, sel: Sel): Step => (c) => {
  c.ed.input.sel = () => sel
  c.ed.review(accept)
}
const type = (p: number, o: number, t: string): Step => (c) => opInsert(c.ed, at(p, o), t)
const undo: Step = (c) => c.ed.undo()
const redo: Step = (c) => c.ed.redo()

/** Ann does `a` and Bob `b` at once, in both orders at the hub: `want`; then Ann takes hers back and does it again: the letter of Bob stays, and both have the same */
function both(name: string, body: string, a: Step, b: Step, want: string[]) {
  for (const [who, late] of [['Ann', 1], ['Bob', 0]] as const)
    test(`${name}; ${who} first`, () =>
      room(body, async (ann, bob) => {
        ;[ann, bob][late].wire.ms = 15
        a(ann)
        b(bob)
        await settle([ann, bob])
        await same([ann, bob], want)
        for (const step of [undo, redo]) {
          step(ann)
          await settle([ann, bob])
          expect(said(bob.st.blocks).join('').split('Q').length).toBe(2)
          await same([ann, bob], said(ann.st.blocks))
        }
      }))
}

describe('collab docx: typing while somebody accepts or rejects changes (#666)', () => {
  both('all accepted, a letter in the insertion', ONE, review(true), type(0, 10, 'Q'), ['One two thQree four five'])
  both('all rejected, a letter in the deletion', ONE, review(false), type(0, 20, 'Q'), ['One  oQld five'])
  both('all accepted, a letter before the first change', ONE, review(true), type(0, 2, 'Q'), ['OnQe two three four five'])
  both('all accepted, a letter after the last', ONE, review(true), type(0, 25, 'Q'), ['One two three four fiQve'])
  both('all accepted, a letter between two changes', p(ins('ab'), run('cdef'), gone('gh'), run('ij')), review(true), type(0, 4, 'Q'), ['abcdQefij'])
  both('all accepted, a letter between two deletions', p(gone('ab'), run('cdef'), gone('gh'), run('ij')), review(true), type(0, 4, 'Q'), ['cdQefij'])
  both('all rejected, a letter between two insertions', p(ins('ab'), run('cdef'), ins('gh'), run('ij')), review(false), type(0, 4, 'Q'), ['cdQefij'])
  both('equal characters', p(gone('aa'), run('aaaa'), gone('aa'), run('aa')), review(true), type(0, 4, 'Q'), ['aaQaaaa'])
  both('a part of the paragraph chosen', p(ins('ab'), run('cd'), gone('ef'), run('gh'), ins('ij')), some(true, at(0, 0, 0, 7)), type(0, 3, 'Q'), ['abcQdgh+ij+'])
  both('a part of a deletion chosen', p(ins('ab'), run('cd'), gone('efef'), run('gh')), some(true, at(0, 0, 0, 6)), type(0, 3, 'Q'), ['abcQd-ef-gh'])
  both('two paragraphs accepted', ONE + ONE, review(true), type(1, 10, 'Q'), ['One two three four five', 'One two thQree four five'])
  both('two paragraphs, two changes each', p(gone('ab'), run('cdef'), gone('gh'), run('ij')) + ONE, review(true), type(0, 4, 'Q'), ['cdQefij', 'One two three four five'])
  both('a paragraph mark that goes', pm('del', run('ab'), gone('cd'), run('ef')) + p(run('gh'), gone('ij'), run('kl')), review(true), type(1, 1, 'Q'), ['abefgQhkl'])
  both('an inserted paragraph mark rejected', pm('ins', run('ab'), ins('cd'), run('ef')) + p(run('gh'), ins('ij'), run('kl')), review(false), type(0, 5, 'Q'), ['abeQfghkl'])
})

describe('collab docx: a review, and more at the same moment', () => {
  const enter = (q: number, o: number): Step => (c) => opEnter(c.ed, at(q, o))
  both('Enter in the insertion', ONE, review(true), (c) => (enter(0, 7)(c), type(1, 0, 'Q')(c)), ['One two', 'Q three four five'])
  both('Enter between two deletions', p(gone('ab'), run('cdef'), gone('gh'), run('ij')), review(true), (c) => (enter(0, 4)(c), type(1, 0, 'Q')(c)), ['cd', 'Qefij'])
  both('a deletion over two changes', p(ins('ab'), run('cdef'), gone('gh'), run('ij')), review(true), (c) => (opDelete(c.ed, at(0, 1, 0, 5)), type(0, 1, 'Q')(c)), ['aQfij'])
  both('bold on the text between two changes', p(ins('ab'), run('cdef'), gone('gh'), run('ij')), review(true), (c) => (((c.ed.input.sel = () => at(0, 3, 0, 5)), c.ed.format({ b: true }, { b: true })), type(0, 4, 'Q')(c)), ['abcdQefij'])

  for (const [name, mine, theirs, want] of [
    ['the same accepted by both', true, true, ['abcdefij', 'end']],
    ['the same rejected by both', false, false, ['cdefghij', 'end']],
  ] as const)
    test(name, () =>
      room(p(ins('ab'), run('cdef'), gone('gh'), run('ij')) + p(run('end')), async (ann, bob) => {
        review(mine)(ann)
        review(theirs)(bob)
        await settle([ann, bob])
        await same([ann, bob], [...want])
      }))

  test('in the cells of a table, and with more changes in a paragraph than one operation tells', () =>
    room(table([['cell']]) + p(...Array.from({ length: 1300 }, () => gone('x') + run('a'))), async (ann, bob) => {
      bob.wire.ms = 15
      review(true)(ann)
      type(1, 2201, 'Q')(bob)
      await settle([ann, bob])
      await same([ann, bob], ['[tbl]', `${'a'.repeat(1100)}Q${'a'.repeat(200)}`])
    }))

  test('random: a word typed while all is accepted or rejected is where it was typed', async () => {
    for (let seed = 1; seed <= Number(process.env.REVIEW_SEEDS ?? 25); seed++) {
      let x = seed * 7919
      const rand = (n: number) => (x = (x * 48271) % 2147483647) % n
      /** the paragraphs, a character and how it is marked each */
      const paras = Array.from({ length: 1 + rand(3) }, () => Array.from({ length: 2 + rand(5) }, () => ({ k: rand(3), text: 'abcab'.slice(rand(3), 3 + rand(3)), b: rand(3) === 0 })))
      const body = paras.map((rs) => p(...rs.map((r) => [run, ins, gone][r.k](r.text, r.b ? '<w:b/>' : '')))).join('')
      const accept = rand(2) === 0
      const q = rand(paras.length)
      const o = rand(paras[q].reduce((n, r) => n + r.text.length, 0) + 1)
      const want = paras.map((rs, i) => {
        let n = 0
        const cs = rs.flatMap((r) => [...r.text].map((c) => [n++, r.k === (accept ? 2 : 1) ? '' : c] as const))
        return cs.map(([m, c]) => (i === q && m === o ? 'WORDS' : '') + c).join('') + (i === q && o === n ? 'WORDS' : '')
      })
      await room(body, async (ann, bob) => {
        ann.wire.ms = rand(12)
        bob.wire.ms = rand(12)
        // (all of it before the other's arrives: where the caret goes then is another matter, see #430)
        for (let i = 0; i < 5; i++) opInsert(bob.ed, at(q, o + i), 'WORDS'[i])
        review(accept)(ann)
        await settle([ann, bob])
        const plain = (c: Copy) => c.st.blocks.map((b) => runsText((b as Paragraph).runs as RRun[]))
        expect([seed, ...plain(ann)]).toEqual([seed, ...plain(bob)])
        expect([seed, ...plain(bob)]).toEqual([seed, ...want])
      })
    }
  }, 120_000)
})

describe('collab docx: a review taken back and made again, somebody typing beside it', () => {
  const MANY = p(gone('ab'), run('cd'), ins('ef'), run('gh', '<w:b/>'), gone('ij'), run('kl'), ins('mn'))
  for (const [accept, want] of [[true, 'cdefghklmn'], [false, 'abcdghijkl']] as const)
    test(accept ? 'accepted' : 'rejected', () =>
      room(MANY + ONE + p(run('end')), async (ann, bob) => {
        const was = said(ann.st.blocks)
        const now = [want, accept ? 'One two three four five' : 'One  old five', 'end']
        let typed = ''
        for (const [step, texts] of [[review(accept), now], [undo, was], [redo, now], [undo, was]] as const) {
          step(ann)
          opInsert(bob.ed, at(2, 3 + typed.length), 'x')
          typed += 'x'
          await settle([ann, bob])
          await same([ann, bob], [...texts.slice(0, 2), 'end' + typed])
        }
      }))
})

describe('what a review replaced', () => {
  const edited = async (body: string, step: (ed: DocxEditor) => void) => {
    const x = await load(await bareDocx(body))
    let got: [Paragraph[], Paragraph[]] | undefined
    x.ed.onCommit = (c) => void (c.kind === 'paras' && (got = [c.before, c.next]))
    step(x.ed)
    return got!
  }
  test('each place, forth and back', async () => {
    const [a, b] = await edited(ONE, (ed) => ed.review(true, true))
    expect(reviewCuts(a, b)).toEqual([[18, 4, 0]])
    expect(reviewCuts(b, a)).toEqual([[18, 0, 4]])
    expect(reviewSteps(a[0], b[0])!.map((s) => [s.splice.at, s.splice.del, s.splice.look])).toEqual([[4, 23, true], [18, 4, undefined]])
  })
  test('typing, a deletion and a format are none', async () => {
    for (const step of [(ed: DocxEditor) => opInsert(ed, at(0, 6), 'x'), (ed: DocxEditor) => opDelete(ed, at(0, 1, 0, 8)), (ed: DocxEditor) => opEnter(ed, at(0, 6)), (ed: DocxEditor) => opBackspace(ed, at(0, 1))]) {
      const [a, b] = await edited(ONE, step)
      expect(a.length === 1 && b.length === 1 ? reviewSteps(a[0], b[0]) : undefined).toBeUndefined()
    }
  })
})

describe('collab docx: a format given while somebody accepts or rejects changes (#431)', () => {
  for (const [who, late] of [['Ann', 1], ['Bob', 0]] as const)
    for (const [accept, text] of [[true, 'One two three four six'], [false, 'One  five six']] as const)
      test(`all ${accept ? 'accepted' : 'rejected'}, the paragraph made bold; ${who} first`, () =>
        room(p(run('One '), ins('two three'), run(' '), accept ? ins('four') : gone('five'), run(' six')), async (ann, bob) => {
          ;[ann, bob][late].wire.ms = 15
          review(accept)(ann)
          bob.ed.input.sel = () => at(0, 0, 0, 100)
          bob.ed.format({ b: true }, { b: true })
          await settle([ann, bob])
          await same([ann, bob], [text])
          for (const c of [ann, bob]) for (const r of (c.st.blocks[0] as Paragraph).runs) expect(r).toMatchObject({ s: { b: true } })
        }))
})

/**
 * Two people join, split or delete over the same paragraphs at the same moment (#149): what neither deleted is in the
 * document once, what one of them deleted is gone, and every split and join stands; the same whoever's the hub has first.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { DocxCollab, type DocxOp } from '../src/collab/docx'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert, opInsertRuns } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { idsTwice } from './collab-fuzz-docx'
import { bareDocx, para } from './docx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}

/** `wire.ms`: how long a message takes */
async function join(hub: CollabHub, name: string, src: Blob) {
  const x = await load(src)
  registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
  const wire = { ms: 1 }
  const collab = startCollab(x.client, { transport: new MemoryTransport(hub, () => wire.ms), room: 'd', user: { name } })
  return { ...x, name, wire, collab }
}
type Copy = Awaited<ReturnType<typeof join>>

async function settle(cs: Copy[]) {
  for (let i = 0; i < 500; i++) {
    await sleep(2)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

/** the paragraphs as text, `^` before the part after a page break */
const said = (blocks: Block[]): string[] => blocks.map((b) => (b.t === 'p' ? (b.pb ? '^' : '') + runsText(b.runs as RRun[]) : `[${b.t}]`))
const pids = (c: Copy) => c.st.blocks.map((b) => (b as Paragraph).pid)
const xmlOf = async (file: Blob) => new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(file))).bytes('word/document.xml'))

/** every copy, its file (saved twice alike) and one that joins later (the whole history, a snapshot) hold `want` */
async function same(cs: Copy[], want: string[], hub: CollabHub, src: Blob) {
  const files: string[] = []
  const digests: unknown[] = []
  const check = async (client: DocumentClient) => {
    const first = await client.call('save')
    const again = await load(first)
    expect(said(again.st.blocks)).toEqual(want)
    again.client.destroy()
    files.push(await xmlOf(first))
    expect(await xmlOf(await client.call('save'))).toBe(files[files.length - 1])
    digests.push(await client.call('collab.digest'))
  }
  for (const c of cs) {
    expect(said(c.st.blocks)).toEqual(want)
    expect(idsTwice(c.st.blocks)).toEqual([])
    await check(c.client)
  }
  expect(new Set(cs.map((c) => JSON.stringify(pids(c)))).size).toBe(1)
  const taken = await DocumentClient.open(src, { worker: false })
  const snap = await compact(taken, { batches: hub.rooms.get('d')!.log })
  const late = await DocumentClient.open(src, { worker: false })
  await compact(late, { from: decode<Snapshot>(encode(snap)), batches: [] })
  for (const c of [taken, late]) {
    await check(c)
    c.destroy()
  }
  expect(new Set(files).size).toBe(1)
  expect(new Set(digests).size).toBe(1)
}

const at = (a: number, o: number, b = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(b), o: p } })
const line = (t: string) => [{ t: 'text', text: t } as unknown as RRun & Inline]
const body = (...texts: string[]) => texts.map((t) => para(t)).join('')
const FOUR = body('Alpha', 'Beta', 'Gamma', 'End')
const CUT = (a: string, b: string) => `<w:p><w:r><w:t>${a}</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>${b}</w:t></w:r></w:p>`

type Step = (c: Copy) => void
const back = (p: number): Step => (c) => opBackspace(c.ed, at(p, 0))
const fwd = (p: number, o: number): Step => (c) => opDeleteForward(c.ed, at(p, o))
const enter = (p: number, o: number): Step => (c) => opEnter(c.ed, at(p, o))
const del = (a: number, o: number, b: number, p: number): Step => (c) => opDelete(c.ed, at(a, o, b, p))
const type = (p: number, o: number, t: string): Step => (c) => opInsert(c.ed, at(p, o), t)
const paste = (p: number, o: number, ...ls: string[]): Step => (c) => opInsertRuns(c.ed, at(p, o), ls.map(line))
const list = (a: number, b = a): Step => (c) => {
  c.ed.input.sel = () => at(a, 0, b, 1)
  c.ed.setPara({ list: 'bullet' }, {}, at(a, 0, b, 1))
}
const all = (...steps: Step[]): Step => (c) => steps.forEach((s) => s(c))

/** `n` editors on `doc`: each does its steps before it hears of the others, the hub has them in the order `first` says */
async function room(doc: string, n: number, run: (cs: Copy[], hub: CollabHub, src: Blob) => Promise<void>) {
  const hub = new CollabHub()
  const src = await bareDocx(doc)
  const cs: Copy[] = []
  for (let i = 0; i < n; i++) cs.push(await join(hub, 'ABC'[i], src))
  await settle(cs)
  try {
    await run(cs, hub, src)
  } finally {
    for (const c of cs) {
      c.collab.close()
      c.client.destroy()
    }
  }
}
async function race(cs: Copy[], first: number[], steps: Step[]) {
  first.forEach((who, k) => (cs[who].wire.ms = 1 + k * 12))
  cs.forEach((c, i) => steps[i](c))
  await settle(cs)
  for (const c of cs) c.wire.ms = 1
}

/** both orders at the hub give `want` */
function both(name: string, doc: string, a: Step, b: Step, want: string[]) {
  test(name, async () => {
    for (const first of [[0, 1], [1, 0]])
      await room(doc, 2, async (cs, hub, src) => {
        await race(cs, first, [a, b])
        await same(cs, want, hub, src)
      })
  })
}

describe('collab docx: the same paragraphs joined, split, deleted by two at the same moment', () => {
  both('two joins, one after the other', FOUR, back(1), back(2), ['AlphaBetaGamma', 'End'])
  both('two joins with Delete', FOUR, fwd(0, 5), fwd(1, 4), ['AlphaBetaGamma', 'End'])
  both('the same join twice', FOUR, back(1), back(1), ['AlphaBeta', 'Gamma', 'End'])
  both('a split of the paragraph another is joined to', FOUR, enter(0, 2), back(1), ['Al', 'phaBeta', 'Gamma', 'End'])
  both('a split of the paragraph joined', FOUR, enter(1, 2), back(1), ['AlphaBe', 'ta', 'Gamma', 'End'])
  both('two splits', FOUR, enter(1, 1), enter(1, 3), ['Alpha', 'B', 'et', 'a', 'Gamma', 'End'])
  both('two splits at one place', FOUR, enter(1, 2), enter(1, 2), ['Alpha', 'Be', '', 'ta', 'Gamma', 'End'])
  both('two deletions over paragraphs that overlap', FOUR, del(0, 1, 1, 3), del(1, 1, 2, 2), ['Amma', 'End'])
  both('a deletion inside another', FOUR, del(0, 2, 3, 1), del(1, 1, 2, 2), ['Alnd'])
  both('a split inside a deletion', FOUR, enter(1, 2), del(0, 1, 2, 1), ['A', 'amma', 'End'])
  both('lines pasted inside a deletion', FOUR, paste(1, 2, 'one', 'two'), del(0, 1, 2, 1), ['Aone', 'twoamma', 'End'])
  both('lines pasted in the paragraph joined', FOUR, paste(1, 2, 'one', 'two'), back(1), ['AlphaBeone', 'twota', 'Gamma', 'End'])
  both('lines pasted at two places of a paragraph', FOUR, paste(1, 1, 'a', 'b'), paste(1, 3, 'c', 'd'), ['Alpha', 'Ba', 'betc', 'da', 'Gamma', 'End'])
  both('several changes on each side, sent one by one', FOUR,
    all(enter(1, 2), type(2, 0, 'X'), back(1)),
    all(back(2), enter(1, 6), type(2, 0, 'Y')),
    ['AlphaBe', 'XtaGa', 'Ymma', 'End'])
  both('a line typed after an Enter in the paragraph another joins', FOUR, all(enter(1, 4), type(2, 0, 'new line')), back(1), ['AlphaBeta', 'new line', 'Gamma', 'End'])

  // equal characters on both sides: the texts do not say which went (the second case of #149)
  const TA = body('ta', 'tax', 'End')
  both('a deletion between equal characters, and one of the first of them', TA, del(0, 0, 1, 0), del(0, 0, 0, 2), ['tax', 'End'])
  both('… and a word typed in what stays', TA, del(0, 0, 1, 0), type(1, 1, 'Z'), ['tZax', 'End'])
  both('… and a word typed in what goes', TA, del(0, 2, 1, 2), type(1, 1, 'Z'), ['taZx', 'End'])
  both('an Enter before an empty paragraph another joins', body('One', '', 'Two'), enter(0, 3), back(2), ['One', '', 'Two'])

  both('text deleted over the place of a split', FOUR, enter(2, 2), del(2, 1, 2, 4), ['Alpha', 'Beta', 'G', 'a', 'End'])

  test('which paragraph keeps its id: the one its start is in', async () => {
    for (const first of [[0, 1], [1, 0]]) {
      await room(FOUR, 2, async (cs) => {
        const [alpha, , , end] = pids(cs[0])
        await race(cs, first, [back(1), back(2)])
        expect(pids(cs[0])).toEqual([alpha, end])
      })
      await room(FOUR, 2, async (cs) => {
        const [alpha, beta, gamma, end] = pids(cs[0])
        let made: (number | undefined)[] = []
        await race(cs, first, [all(enter(1, 1), (c) => (made = [pids(c)[2]])), all(enter(1, 3), (c) => made.push(pids(c)[2]))])
        expect(pids(cs[0])).toEqual([alpha, beta, ...made, gamma, end])
      })
    }
  })
})

describe('collab docx: a change of paragraphs and one of their look at the same moment', () => {
  test('a paragraph made a list item while the other splits it, or joins the next one to it: both stand', async () => {
    for (const first of [[0, 1], [1, 0]])
      for (const [step, want, items] of [[enter(1, 2), ['Alpha', 'Be', 'ta', 'Gamma', 'End'], [1, 2]], [back(2), ['Alpha', 'BetaGamma', 'End'], [1]]] as const)
        await room(FOUR, 2, async (cs, hub, src) => {
          await race(cs, first, [list(1), step])
          await same(cs, [...want], hub, src)
          for (const c of cs) expect(c.st.blocks.flatMap((b, i) => ((b as Paragraph).lst ? [i] : []))).toEqual([...items])
        })
  })
})

describe('collab docx: a paragraph a page break cuts, changed by two', () => {
  const DOC = para('Alpha') + CUT('Pre', 'Post') + para('Gamma') + para('End')
  both('joined at both ends', DOC, back(1), back(3), ['AlphaPre', '^PostGamma', 'End'])
  both('split before the break, joined after it', DOC, enter(1, 1), back(3), ['Alpha', 'P', 're', '^PostGamma', 'End'])
  both('the break taken out, and a split after it', DOC, back(2), enter(2, 2), ['Alpha', 'PrePo', 'st', 'Gamma', 'End'])
  both('the part after the break deleted, and a split at its end', DOC, del(1, 3, 2, 4), enter(2, 4), ['Alpha', 'Pre', '', 'Gamma', 'End'])
  both('typed in the paragraph another joins to its last part', DOC, type(3, 1, 'XYZ'), back(3), ['Alpha', 'Pre', '^PostGXYZamma', 'End'])
})

describe('collab docx: three at once', () => {
  test('joins, splits and typing, in every order at the hub', async () => {
    for (const first of [[0, 1, 2], [0, 2, 1], [1, 0, 2], [1, 2, 0], [2, 0, 1], [2, 1, 0]]) {
      await room(FOUR, 3, async (cs, hub, src) => {
        await race(cs, first, [back(1), back(2), back(3)])
        await same(cs, ['AlphaBetaGammaEnd'], hub, src)
      })
      await room(FOUR, 3, async (cs, hub, src) => {
        await race(cs, first, [all(enter(0, 2), type(1, 0, 'X')), all(back(1), type(0, 9, 'Y')), all(enter(1, 2), back(3))])
        await same(cs, ['Al', 'XphaBe', 'taYGamma', 'End'], hub, src)
      })
    }
  }, 30_000)
})

describe('collab docx: undo and redo after two changed the same paragraphs', () => {
  type Undone = [name: string, doc: string, a: Step, b: Step, both: string[], aUndone: string[], bUndone: string[]]
  // (a step whose paragraph is in another by now is left out)
  const cases: Undone[] = [
    ['two joins', FOUR, back(1), back(2), ['AlphaBetaGamma', 'End'], ['Alpha', 'BetaGamma', 'End'], ['AlphaBetaGamma', 'End']],
    ['a split and a join', FOUR, enter(0, 2), back(1), ['Al', 'phaBeta', 'Gamma', 'End'], ['AlphaBeta', 'Gamma', 'End'], ['Al', 'phaBeta', 'Gamma', 'End']],
    ['a split of the paragraph joined', FOUR, enter(1, 2), back(1), ['AlphaBe', 'ta', 'Gamma', 'End'], ['AlphaBe', 'ta', 'Gamma', 'End'], ['Alpha', 'Be', 'ta', 'Gamma', 'End']],
    ['two splits', FOUR, enter(1, 1), enter(1, 3), ['Alpha', 'B', 'et', 'a', 'Gamma', 'End'], ['Alpha', 'Bet', 'a', 'Gamma', 'End'], ['Alpha', 'B', 'et', 'a', 'Gamma', 'End']],
    ['lines pasted in the paragraph joined', FOUR, paste(1, 2, 'one', 'two'), back(1), ['AlphaBeone', 'twota', 'Gamma', 'End'], ['AlphaBeone', 'twota', 'Gamma', 'End'], ['Alpha', 'Beone', 'twota', 'Gamma', 'End']],
  ]
  for (const [name, doc, a, b, merged, aUndone, bUndone] of cases)
    test(name, async () => {
      for (const first of [[0, 1], [1, 0]])
        for (const [who, want] of [[0, aUndone], [1, bUndone]] as const)
          await room(doc, 2, async (cs, hub, src) => {
            await race(cs, first, [a, b])
            cs[who].ed.undo()
            await settle(cs)
            await same(cs, want, hub, src)
            cs[who].ed.redo()
            await settle(cs)
            await same(cs, merged, hub, src)
            // both at the same moment: one of the two may be left out
            cs[who].ed.undo()
            cs[1 - who].ed.undo()
            await settle(cs)
            const now = said(cs[0].st.blocks)
            expect(now.join('').replace(/one|two/g, '')).toBe('AlphaBetaGammaEnd')
            await same(cs, now, hub, src)
          })
    }, 30_000)

  test('the undo of a join does not bring back text the other deleted, or moved to a paragraph of theirs', async () => {
    for (const first of [[0, 1], [1, 0]]) {
      await room(body('Alpha', '', 'Beta', 'End'), 2, async (cs, hub, src) => {
        await race(cs, first, [back(2), all(enter(2, 0), type(3, 0, 'X'))])
        await same(cs, ['Alpha', '', 'XBeta', 'End'], hub, src)
        cs[0].ed.undo()
        await settle(cs)
        const now = said(cs[0].st.blocks)
        expect(now.join('')).toBe('AlphaXBetaEnd')
        await same(cs, now, hub, src)
      })
      await room(para('Alpha') + CUT('Pre', 'Post') + para('End'), 2, async (cs, hub, src) => {
        await race(cs, first, [back(1), del(1, 0, 2, 4)])
        const now = said(cs[0].st.blocks)
        expect(now.join('')).toBe('AlphaEnd')
        await same(cs, now, hub, src)
        cs[0].ed.undo()
        await settle(cs)
        const then = said(cs[0].st.blocks)
        expect(then.join('')).toBe('AlphaEnd')
        await same(cs, then, hub, src)
      })
    }
  })
})

describe('collab docx: ops of other editors', () => {
  const adapter = new DocxCollab(null as never)
  const p = (pid: number, text: string, from?: number) => ({ t: 'p', pid, ps: {}, runs: text ? line(text) : [], ...(from ? { from, orig: [] } : {}) }) as unknown as Paragraph
  const paras = (before: number[], base: string[] | undefined, next: Paragraph[], more: object = {}): DocxOp => ({ t: 'paras', before, next, ...(base ? { base } : {}), ...more }) as DocxOp
  const text = (op: DocxOp | null) => (op?.t === 'paras' ? [op.before, op.next.map((x) => runsText(x.runs as RRun[]))] : op)

  test('an op that does not say what it found (an older one): the last one stays, as before', () => {
    const join = paras([1, 2], undefined, [p(1, 'AlphaBeta')])
    const split = paras([2], ['Beta'], [p(2, 'Be'), p(9, 'ta', 2)])
    expect(text(adapter.transform(join, split))).toEqual([[1, 2], ['AlphaBeta']])
    expect(adapter.transform(split, join)).toMatchObject({ t: 'blocks', before: [], next: [{ pid: 9 }] })
  })

  test('what an op says it replaced is not taken where it cannot be', () => {
    const join = (cuts: unknown) => paras([1, 2], ['ta', 'tax'], [p(1, 'tax')], { cuts })
    const typed: DocxOp = { t: 'text', pid: 2, at: 1, del: 0, ins: line('Z') }
    expect(text(adapter.transform(join([[0, 3, 0]]), typed))).toEqual([[1, 2], ['tZax']])
    const told = text(adapter.transform(join(undefined), typed))
    for (const wrong of [null, 'x', 7, {}, [1], [[0]], [[0, 3]], [[-1, 3, 0]], [[0, 2, 0]], [[0, 3.5, 0]], [[0, '3', 0]], [[0, 99, 0]], [[1e300, 3, 0]], [[0, 3, 1e9]], [[4, 3, 0], [0, 0, 0]], [[NaN, 3, 0]]])
      expect(text(adapter.transform(join(wrong), typed))).toEqual(told)
  })

  test('ops of an odd shape are no reason to stop', () => {
    const good = paras([1, 2], ['Alpha', 'Beta'], [p(1, 'AlphaBeta')])
    for (const odd of [paras([1, 2], ['Alpha'], [p(1, 'x')]), paras([1], ['Alpha'], []), paras([1, 2], [1, 2] as never, [p(1, 'x')]), paras([1, 3], ['Alpha', 'Beta'], [p(1, 'x')]), paras([1], ['other'], [p(1, 'x')])]) {
      expect(() => adapter.transform(good, odd)).not.toThrow()
      expect(() => adapter.transform(odd, good)).not.toThrow()
    }
  })

  test('a paragraph that lost its part after a page break is not written as the file has it', () => {
    const part = (t: string) => ({ ...p(2, t), pb: true }) as Paragraph
    const cut = paras([2, 2], ['Pre', 'Post'], [{ ...p(2, 'Pre'), edited: true }])
    const split = paras([2, 2], ['Pre', 'Post'], [p(2, 'Pre'), part('Post'), p(9, '')])
    for (const r of [adapter.transform(cut, split), adapter.transform(split, cut)]) expect(r?.t === 'paras' && r.next[0]).toMatchObject({ pid: 2, edited: true })
  })

  test('thousands of paragraphs changed by both: no more than a moment', () => {
    const n = 20_000
    const ids = Array.from({ length: n }, (_, i) => i + 1)
    const base = ids.map((i) => `paragraph ${i}`)
    // (each accepted changes all over the text)
    const mine = paras(ids, base, ids.map((i, k) => p(i, base[k] + (k % 2 ? ' one' : ''))))
    const theirs = paras(ids, base, ids.map((i, k) => p(i, (k % 3 ? '' : 'two ') + base[k])))
    const t = performance.now()
    const r = adapter.transform(mine, theirs)
    expect(performance.now() - t).toBeLessThan(3000)
    // (the first of them only the other changed)
    expect(r?.t === 'paras' && r.next.length).toBe(n - 1)
    expect(r?.t === 'paras' && runsText(r.next[2].runs as RRun[])).toBe('two paragraph 4 one')
  })
})

/**
 * Undo and redo of deletions over a table or a section break while another edits the same place: for steps made one after
 * the other the result is exact. A character is in the document if and only if no deletion in force took it out, and so is
 * the start of a paragraph (#141).
 */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { bkey } from '../src/collab/docx'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { Trace } from '../src/react/docx/trace'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}
type E = Awaited<ReturnType<typeof load>>
const shows = (x: E) => x.st.blocks.map((b) => (b.t === 'p' ? runsText(b.runs as RRun[]) : b.t === 'tbl' ? '[t]' : '§')).join(' | ')

async function room(src: Blob, names: string) {
  const hub = new CollabHub()
  const all = await Promise.all(
    [...names].map(async (name) => {
      const x = await load(src)
      registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
      return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name } }) }
    }),
  )
  const quiet = async () => {
    for (let i = 0; i < 2000; i++) {
      await new Promise((r) => (i < 60 ? setImmediate(r) : setTimeout(r, 1)))
      await Promise.all(all.map((x) => x.collab.session.idle()))
      if (all.every((x) => x.collab.session.rev === all[0].collab.session.rev && !x.ed.busy && x.collab.pending === 0 && x.collab.status === 'live')) return
    }
    throw new Error('did not settle')
  }
  /** what all show, and all files */
  const shown = async () => {
    await quiet()
    const out = shows(all[0])
    for (const x of all) {
      expect(shows(x)).toBe(out)
      const again = await load(await x.client.call('save'))
      expect(shows(again)).toBe(out)
      again.client.destroy()
    }
    return out
  }
  await quiet()
  return { a: all[0], b: all[1], c: all[2], quiet, shown, close: () => all.forEach((x) => (x.collab.close(), x.client.destroy())) }
}
const two = (src: Blob) => room(src, 'AB')
const T = table([['t']])
const doc = (...texts: string[]) => texts.map((t) => (t === '[t]' ? T : para(t))).join('')
type Kept = { log: { out: unknown[]; put: unknown[] }[][]; now: Map<number, unknown[]> }
const traceOf = (x: E) => (x.ed as unknown as { trace: Kept }).trace
const at = (a: number, o: number, f = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(f), o: p } })

describe('deletions over a table, undone and redone in turn with those of another', () => {
  type Move = [who: 'A' | 'B' | 'both', ...what: ('undo' | 'redo' | Sel)[]]
  const cases: [name: string, src: string, moves: Move[], want: string][] = [
    ['a deletion in what is left', doc('Alpha', '[t]', 'Subtotal', 'XYZ', 'End'), [['A', at(0, 5, 2, 8)], ['A', 'undo'], ['B', at(2, 7, 3, 3)], ['A', 'redo']], 'Alpha | End'],
    ['a join to what is left', doc('Alpha', '[t]', 'Subtotal', 'XYZ', 'End'), [['A', at(0, 5, 2, 3)], ['A', 'undo'], ['B', at(2, 8, 3, 0)], ['A', 'redo']], 'Alphatotal | XYZ | End'],
    ['characters of two units', doc('ab', '[t]', '😀d', 'ef', 'gh'), [['A', at(0, 2, 2, 3)], ['A', 'undo'], ['B', at(2, 3, 3, 0)], ['A', 'redo']], 'ab | ef | gh'],
    ['a deletion made again twice', doc('ab', '[t]', 'cd', 'ef', 'gh'), [['A', at(0, 2, 2, 0)], ['A', 'undo'], ['B', at(2, 1, 3, 2)], ['A', 'redo'], ['A', 'undo'], ['B', 'undo'], ['A', 'redo']], 'abcd | ef | gh'],
    ['two paragraphs of the step joined', doc('ab', '[t]', 'cd', 'ef', 'gh'), [['A', at(0, 2, 3, 0)], ['A', 'undo'], ['B', at(2, 2, 3, 0)], ['A', 'redo']], 'abef | gh'],
    ['at once, a text that ends like the deleted one', doc('Alpha', '[t]', 'Subtotal', 'total', 'End'), [['both', at(0, 5, 2, 8), at(2, 0, 3, 0)], ['A', 'undo'], ['A', 'redo']], 'Alpha | total | End'],
    ['at once, one over the other', doc('Alpha', '[t]', 'Subtotal', 'total', 'Al', 'End'), [['both', at(0, 1, 2, 5), at(0, 3, 3, 0)], ['A', 'undo']], 'Alptotal | [t] | Subtotal | Al | End'],
    ['at once, one paragraph by both', doc('One', 'Alpha', '[t]', 'Two', 'End'), [['both', at(1, 0, 3, 3), at(0, 3, 1, 5)], ['B', 'undo'], ['A', 'undo']], 'One | Alpha | [t] | Two | End'],
    ['a join to an emptied paragraph', doc('Alpha', '[t]', 'Subtotal', 'total', 'End'), [['A', at(0, 5, 2, 8)], ['A', 'undo'], ['B', at(2, 0, 3, 0)], ['A', 'redo']], 'Alpha | total | End'],
    ['a paragraph another deleted and brought back', doc('ab', '[t]', 'cd', 'ef', 'gh'), [['A', at(0, 1, 2, 2)], ['A', 'undo'], ['B', at(0, 2, 2, 2)], ['B', 'undo'], ['A', 'redo']], 'a | ef | gh'],
  ]
  for (const [name, src, moves, want] of cases)
    test(name, async () => {
      const r = await two(await bareDocx(src))
      for (const [who, ...what] of moves) {
        what.forEach((w, i) => {
          const x = who === 'A' || (who === 'both' && !i) ? r.a : r.b
          if (typeof w === 'string') x.ed[w]()
          else opDelete(x.ed, w)
        })
        await r.quiet()
      }
      expect(await r.shown()).toBe(want)
      r.close()
    })
})

/** the other's edit reaches the hub first, and the deletion takes its text along: undone, that is in its own paragraph again (#141) */
describe('a deletion made at the same moment as an edit of what is left, both undone and redone', () => {
  const sect = para('abc', '<w:sectPr><w:pgSz w:w="10000" w:h="15840"/></w:sectPr>')
  const edits: [name: string, edit: (x: E) => void, both: string, without: string, all: string][] = [
    ['the next paragraph joined to it', (x) => opDelete(x.ed, at(2, 3, 3, 0)), 'afghi', 'defghi', 'def | ghi | End'],
    ['text typed in it', (x) => opInsert(x.ed, at(2, 2), 'X'), 'aXf', 'deXf', 'def | ghi | End'],
  ]
  for (const [name, edit, both, without, all] of edits)
    for (const over of ['[t]', '§'])
      test(`${name}, over ${over === '§' ? 'a section break' : 'a table'}`, async () => {
        const tail = name.startsWith('text') ? ' | ghi | End' : ' | End'
        const r = await two(await bareDocx((over === '§' ? sect : para('abc') + T) + para('def') + para('ghi') + para('End')))
        edit(r.b)
        opDelete(r.a.ed, at(0, 1, 2, 2))
        const mid = over === '§' ? ' | §' : ''
        expect(await r.shown()).toBe(both + mid + tail)
        r.a.ed.undo()
        expect(await r.shown()).toBe(`abc | ${over} | ${without}${tail}`)
        r.b.ed.undo()
        expect(await r.shown()).toBe(`abc | ${over} | ${all}`)
        r.b.ed.redo()
        expect(await r.shown()).toBe(`abc | ${over} | ${without}${tail}`)
        r.close()
      })
})

test('text typed at the same moment as a deletion between equal letters: the undo gives back all that was deleted', async () => {
  const sect = '<w:sectPr><w:pgSz w:w="10000" w:h="15840"/></w:sectPr>'
  for (const [text, o] of [['aaa', 2], ['a😀a', 1]] as const)
    for (const over of ['[t]', '§'])
      for (const pa of [0, 2]) {
        const r = await two(await bareDocx((over === '§' ? para(text, sect) : para(text) + T) + para(text) + para('End')))
        opInsert(r.b.ed, at(pa, 0), 'X')
        opDelete(r.a.ed, at(0, o, 2, o))
        const left = [text.slice(0, o), text.slice(o)]
        const both = (pa ? left[0] + 'X' + left[1] : 'X' + text) + (over === '§' ? ' | §' : '') + ' | End'
        const undone = [pa ? text : 'X' + text, over, pa ? 'X' + text : text, 'End'].join(' | ')
        expect(await r.shown()).toBe(both)
        for (const [step, want] of [['undo', undone], ['redo', both], ['undo', undone]] as const) {
          r.a.ed[step]()
          expect(await r.shown()).toBe(want)
        }
        r.b.ed.undo()
        expect(await r.shown()).toBe([text, over, text, 'End'].join(' | '))
        r.close()
      }
})

/**
 * The document as items in order: ^ the start of a paragraph, letters, [t] a table, § a section break, which a deletion
 * leaves. Each letter is there once, so there is no guessing by what a text reads like.
 */
describe('all deletions of two editors in a small document, one undone and redone in turn', () => {
  const place = '<w:sectPr><w:pgSz w:w="10000" w:h="15840"/></w:sectPr>'
  for (const [name, between, src] of [
    ['a table', '[t]', para('ab') + table([['t']]) + para('cd') + para('ef') + para('gh')],
    ['a section break', '§', para('ab', place) + para('cd') + para('ef') + para('gh')],
  ] as const)
    test(`over ${name}`, async () => {
      const file = await bareDocx(src)
      const all = ['^', 'a', 'b', between, '^', 'c', 'd', '^', 'e', 'f', '^', 'g', 'h']
      type Cut = Set<number>
      const left = (cuts: Cut[]) => all.map((_, i) => i).filter((i) => !cuts.some((c) => c.has(i)))
      const render = (cuts: Cut[]) => {
        const out: string[] = []
        let last = 0
        for (const i of left(cuts)) {
          if (all[i] === '^') last = out.push('') - 1
          else if (all[i] === between) out.push(between)
          else out[last] += all[i]
        }
        return out.join(' | ')
      }
      /** the places a caret can be at: the block, the offset, the item before it */
      const places = (cuts: Cut[]) => {
        // (text after a section break without a paragraph of its own is in the one before)
        let [n, b, o] = [-1, 0, 0]
        return left(cuts).flatMap((i): [number, number, number][] => {
          if (all[i] === '^') [b, o] = [++n, 0]
          else if (all[i] === between) n++
          else o++
          return all[i] === between ? [] : [[b, o, i]]
        })
      }
      const deletions = (cuts: Cut[]) => {
        const p = places(cuts)
        return p.flatMap(([b, o, i], k) => p.slice(k + 1).map(([c, q, j]) => ({ sel: at(b, o, c, q), cut: new Set(left(cuts).filter((x) => x > i && x <= j && all[x] !== '§')) as Cut, over: i < 3 && j > 3 })))
      }
      let [n, exact] = [0, 0]
      for (const first of deletions([]))
        for (const undone of [true, false])
          for (const second of deletions(undone ? [] : [first.cut])) {
            // (of what both took out, only the one who did so first knows)
            if (!first.over || [...second.cut].some((i) => first.cut.has(i)) || n++ % 41) continue
            const r = await two(file)
            const by = `${JSON.stringify(first.sel)} ${undone} ${JSON.stringify(second.sel)}`
            opDelete(r.a.ed, first.sel)
            await r.quiet()
            if (undone) r.a.ed.undo()
            await r.quiet()
            opDelete(r.b.ed, second.sel)
            for (let k = 0, on = !undone; k < 4; k++, on = !on) {
              const want = render(on ? [first.cut, second.cut] : [second.cut])
              const got = await r.shown()
              // (text they joined to a paragraph that the first deletion takes away stays in a paragraph of its own)
              const apart = [...second.cut].some((i) => all[i] === '^')
              const letters = (s: string) => (apart ? s.replace(/[ |§]/g, '') : s)
              expect(`${by} ${k}: ${letters(got)}`).toBe(`${by} ${k}: ${letters(want)}`)
              if (got === want) exact++
              on ? r.a.ed.undo() : r.a.ed.redo()
            }
            r.close()
          }
      expect(exact / (4 * Math.ceil(n / 41))).toBeGreaterThan(0.9)
    }, 60_000)
})

test('joins and splits of a long paragraph by another, a deletion over a table in the history: its text is not kept each time', async () => {
  const long = 'abcdefghij'.repeat(5000)
  const r = await two(await bareDocx(para('One') + table([['t']]) + para(long) + para('Two') + para('End')))
  opDelete(r.a.ed, at(0, 1, 2, 1))
  await r.quiet()
  r.a.ed.undo()
  await r.quiet()
  for (let i = 0; i < 10; i++) {
    opDelete(r.b.ed, at(2, 10, 3, 0))
    await r.quiet()
    r.b.ed.undo()
    await r.quiet()
    opEnter(r.b.ed, at(3, 1))
    opInsert(r.b.ed, at(3, 1), 'x')
    await r.quiet()
  }
  const { log, now } = traceOf(r.a)
  expect(log.flat().reduce((n, h) => n + h.out.length + h.put.length, 0)).toBeLessThan(200)
  expect([...now.values()].flat().length).toBeLessThan(50)
  r.close()
})

test('edits without end: what is kept of them has a bound, and so have the paragraphs followed', async () => {
  const r = await two(await bareDocx(doc('abc', '[t]', 'def', 'end')))
  opDelete(r.a.ed, at(0, 1, 2, 2))
  await r.quiet()
  r.a.ed.undo()
  await r.quiet()
  const sizes: number[] = []
  for (let i = 0; i < 12; i++) {
    r.a.ed.input.lastSel = at(3, 0)
    r.a.ed.insertTable(1, 1)
    await r.quiet()
    r.a.ed.undo()
    await r.quiet()
    sizes.push(traceOf(r.a).now.size, traceOf(r.b).now.size)
  }
  expect(Math.max(...sizes)).toBeLessThanOrEqual(4)
  r.close()

  // (more edits than are kept: an undo of one too long ago counts as typed anew; nothing is lost, and nothing there twice)
  const trace = new Trace()
  const p = (text: string) => ({ t: 'p', pid: 1, runs: [{ t: 'text', text, s: {} }] }) as unknown as Block
  trace.of([p('abcd')])
  const first = trace.peek(1)
  trace.changed([p('abcd')], [p('ad')], false, [1, 1])
  for (let i = 0; i < 40_000; i++) trace.changed([p(i % 2 ? 'axd' : 'ad')], [p(i % 2 ? 'ad' : 'axd')], false, [1, 1])
  const { log } = trace as unknown as Kept
  expect(log.flat().reduce((n, h) => n + 1 + h.out.length + h.put.length, 0)).toBeLessThanOrEqual(50_000)
  trace.changed([p('ad')], [p('abcd')], true, [1, 1])
  const ids = trace.peek(1).flatMap((s) => Array.from({ length: s.n }, (_, i) => s.id + i))
  expect([ids.length, new Set(ids).size, ids[0], ids[3]]).toEqual([4, 4, first[0].id, first[0].id + 3])
  expect(ids[1]).toBeGreaterThan(2 ** 40)
})

// what each reads like may not tell whose it is, and a character may be of several units
describe('a deletion over a table made again after another took text out and put some in', () => {
  type Move = (r: Awaited<ReturnType<typeof two>>) => void
  const again: Move[] = [(r) => opDelete(r.a.ed, at(0, 1, 2, 3)), (r) => r.a.ed.undo()]
  const redo: Move = (r) => r.a.ed.redo()
  const many = 'b'.repeat(100_001)
  const cases: [name: string, src: string, moves: Move[], want: string][] = [
    ['an emoji for one that begins alike', doc('a😀', '[t]', 'xyz', 'ghi'), [...again, (r) => opInsert(r.b.ed, at(0, 1, 0, 3), '😁'), redo], 'a😁 | ghi'],
    ['a letter with another accent', doc('ae\u0301', '[t]', 'xyz', 'ghi'), [...again, (r) => opInsert(r.b.ed, at(0, 1, 0, 3), 'e\u0300'), redo], 'ae\u0300 | ghi'],
    ['an emoji of several', doc('a👩‍💻', '[t]', 'xyz', 'ghi'), [...again, (r) => opInsert(r.b.ed, at(0, 1, 0, 6), '👩‍🚀'), redo], 'a👩‍🚀 | ghi'],
    ['the same letters typed elsewhere', doc('abc', '[t]', 'def', 'ghi'), [...again, (r) => opDelete(r.b.ed, at(0, 1, 0, 3)), (r) => opInsert(r.b.ed, at(0, 0), 'bc'), redo], 'bca | ghi'],
    ['the same letters typed at the same place', doc('abc', '[t]', 'def', 'ghi'), [...again, (r) => opDelete(r.b.ed, at(0, 1, 0, 3)), (r) => opInsert(r.b.ed, at(0, 1), 'bc'), redo], 'abc | ghi'],
    ['the same letters brought back by an undo', doc('abc', '[t]', 'def', 'ghi'), [...again, (r) => opDelete(r.b.ed, at(0, 1, 0, 3)), (r) => r.b.ed.undo(), redo], 'a | ghi'],
    ['the letters of several paragraphs typed anew', doc('abc', '[t]', 'def', 'ghi', 'end'), [...again, (r) => opDelete(r.b.ed, at(2, 1, 3, 2)), (r) => opInsert(r.b.ed, at(3, 0), 'ef'), redo], 'a | i | efend'],
    ['very much text, brought back', doc('abc', '[t]', many, 'ghi'), [(r) => opDelete(r.a.ed, at(0, 1, 2, many.length)), again[1], (r) => opDelete(r.b.ed, at(2, 0, 2, many.length)), (r) => r.b.ed.undo(), redo], 'a | ghi'],
  ]
  for (const [name, src, moves, want] of cases)
    test(name, async () => {
      const r = await two(await bareDocx(src))
      for (const move of moves) {
        move(r)
        await r.quiet()
      }
      expect(await r.shown()).toBe(want)
      r.close()
    }, 60_000)
})

describe('undo and redo take and give each what it put in itself, not what was typed next to it', () => {
  type Move = (r: Awaited<ReturnType<typeof room>>) => void
  const three = doc('abc', '[t]', 'def', 'ghi')
  const cases: [name: string, src: string, moves: Move[], want: string][] = [
    ['by another', three, [(r) => opInsert(r.a.ed, at(2, 2), 'X'), (r) => opInsert(r.b.ed, at(2, 3), 'Y'), (r) => opDelete(r.b.ed, at(0, 1, 2, 1)), (r) => r.a.ed.undo()], 'aeYf | ghi'],
    ['by another, and what stood about it is back', doc('def'), [(r) => opInsert(r.a.ed, at(0, 2), 'X'), (r) => opInsert(r.b.ed, at(0, 3), 'Y'), (r) => opDelete(r.b.ed, at(0, 0, 0, 2)), (r) => r.a.ed.undo(), (r) => r.b.ed.undo(), (r) => r.b.ed.undo(), (r) => r.a.ed.redo()], 'deXf'],
    ['in the step after it', three, [(r) => opInsert(r.a.ed, at(2, 2), 'X'), (r) => { (r.a.ed as unknown as { history: { t: number }[] }).history[0].t = 0; opInsert(r.a.ed, at(2, 3), 'Y') }, (r) => opDelete(r.b.ed, at(0, 1, 2, 1)), (r) => r.a.ed.undo()], 'aeXf | ghi'],
    ['redone where it was put, not where it was taken out', three, [(r) => opInsert(r.a.ed, at(2, 1), 'X'), (r) => opDelete(r.b.ed, at(0, 1, 2, 1)), (r) => r.a.ed.undo(), (r) => r.b.ed.undo(), (r) => r.a.ed.redo()], 'abc | [t] | dXef | ghi'],
    ['undone and redone more than once', three, [(r) => opInsert(r.a.ed, at(2, 2), 'X'), (r) => opDelete(r.b.ed, at(0, 1, 2, 1)), (r) => r.a.ed.undo(), (r) => r.a.ed.redo(), (r) => r.a.ed.undo(), (r) => r.b.ed.undo(), (r) => r.a.ed.redo()], 'abc | [t] | deXf | ghi'],
    ['typed on after a redo', three, [(r) => opInsert(r.a.ed, at(2, 2), 'X'), (r) => opDelete(r.b.ed, at(0, 1, 2, 1)), (r) => r.a.ed.undo(), (r) => r.a.ed.redo(), (r) => opInsert(r.a.ed, at(0, 3), 'Y'), (r) => r.a.ed.undo(), (r) => r.a.ed.redo()], 'aeXYf | ghi'],
    ['redone before what another typed after it', doc('ab'), [(r) => opInsert(r.a.ed, at(0, 0), 'aa'), (r) => opInsert(r.b.ed, at(0, 2), 'bb'), (r) => r.a.ed.undo(), (r) => r.a.ed.redo()], 'aabbab'],
    ['redone where it was, the paragraph split after it', three, [(r) => opInsert(r.a.ed, at(2, 2), 'X'), (r) => opDelete(r.b.ed, at(0, 1, 2, 2)), (r) => opEnter(r.b.ed, at(0, 2)), (r) => r.a.ed.undo(), (r) => r.a.ed.redo()], 'aX | f | ghi'],
    ['pieces of one step, each before the last one', three, [...['X', 'Y', 'Z'].map((t): Move => (r) => opInsert(r.a.ed, at(2, 2), t)), (r) => opDelete(r.b.ed, at(0, 1, 2, 1)), (r) => r.a.ed.undo(), (r) => r.a.ed.redo()], 'aeZYXf | ghi'],
    ['the same letters taken out by a third, elsewhere', doc('abc', '[t]', 'dxy', 'ghi'), [(r) => opDelete(r.a.ed, at(0, 1, 2, 1)), (r) => r.a.ed.undo(), (r) => opInsert(r.b.ed, at(2, 3), 'bc'), (r) => opDelete(r.b.ed, at(2, 3, 2, 5)), (r) => opDelete(r.c.ed, at(0, 1, 0, 3)), (r) => r.b.ed.undo(), (r) => r.a.ed.redo()], 'axybc | ghi'],
  ]
  for (const [name, src, moves, want] of cases)
    test(name, async () => {
      const r = await room(await bareDocx(src), 'ABC')
      for (const move of moves) {
        move(r)
        await r.quiet()
      }
      expect(await r.shown()).toBe(want)
      r.close()
    })
})

test('text redone more than once keeps the look another gave it', async () => {
  const r = await two(await bareDocx(doc('abc', '[t]', 'def')))
  const steps = [() => opInsert(r.a.ed, at(2, 2), 'X'), () => opDelete(r.b.ed, at(0, 1, 2, 1)), () => r.a.ed.undo(), () => r.a.ed.redo(), () => ((r.b.ed.input.lastSel = at(0, 2, 0, 3)), r.b.ed.toggle('b')), () => r.a.ed.undo(), () => r.a.ed.redo()]
  for (const step of steps) {
    step()
    await r.quiet()
  }
  expect(await r.shown()).toBe('aeXf')
  for (const { st } of [r.a, r.b]) expect((st.blocks[0] as unknown as { runs: { text: string; s: { b?: boolean } }[] }).runs.filter((x) => x.s.b).map((x) => x.text)).toEqual(['X'])
  r.close()
})

test('long typing is one piece, and a paragraph nothing kept has to do with is not followed on', async () => {
  const r = await two(await bareDocx(doc('abc')))
  for (let i = 0; i < 100; i++) opInsert(r.a.ed, at(0, 3 + i), 'x')
  const { history } = r.a.ed as unknown as { history: { did: Kept['log'] }[] }
  expect([history.length, history[0].did.length, history[0].did[0].length, history[0].did[0][0].put.length]).toEqual([1, 1, 1, 1])
  r.close()

  const trace = new Trace()
  const p = (pid: number, text: string) => [{ t: 'p', pid, runs: [{ t: 'text', text, s: {} }] }] as unknown as Block[]
  trace.of(p(0, 'ab'))
  const [first] = trace.peek(0)
  for (let i = 1; i <= 30_000; i++) {
    trace.of(p(i, 'ab'))
    trace.changed(p(i, 'ab'), p(i, 'axb'), false, [1, 1])
    trace.sweep(() => [{ out: [], put: [first] }])
  }
  const { log, now } = trace as unknown as Kept
  expect(now.size).toBeLessThanOrEqual(25_001)
  expect([now.has(0), now.has(1), now.has(30_000), log.length < now.size]).toEqual([true, false, true, true])
})

/**
 * Steps of all kinds in turn, of both editors, among them undo and redo, in texts with the same letters again and again:
 * after each step both editors and both files show the exact result. A paragraph start or a character is there if and only if
 * the edit that put it in is in force and none that took it out is.
 */
test('random steps of two editors in turn', async () => {
  interface Item {
    ch: string
    by?: Edit
  }
  interface Edit {
    on: boolean
    cut: Set<Item>
  }
  const texts = [
    ['ab', '[t]', 'ba', 'ab'],
    ['a😀b', '[t]', '😀a', 'b😁'],
  ]
  // (some of any kind, and those that were wrong when the letters told what an undo brought back)
  for (const seed of [1, 2, 3, 4, 5, 6, 57, 62, 66, 70, 103, 126, 130, 151, 175, 194, 201, 202, 217, 268, 315, 322, 354, 362]) {
    let x = seed * 7919 + 13
    const random = () => (x = (Math.imul(x, 1103515245) + 12345) >>> 0) / 2 ** 32
    const pick = <T>(l: T[]) => l[Math.floor(random() * l.length)]
    const text = texts[seed % 2]
    const r = await two(await bareDocx(doc(...text)))
    // (what is put in stands after the character before it, or before the one after it: either is right)
    const order: Item[][] = [text.flatMap((t) => (t === '[t]' ? [{ ch: t }] : ['^', ...t].map((ch) => ({ ch })))), []]
    order[1] = [...order[0]]
    const edits: Edit[] = []
    const there = (l: Item[]) => l.filter((i) => (!i.by || i.by.on) && !edits.some((e) => e.on && e.cut.has(i)))
    const render = (l: Item[]) => there(l).map((i) => (i.ch === '^' || i.ch === '[t]' ? ` | ${i.ch}` : i.ch)).join('').replaceAll('^', '').slice(3)
    const done: Edit[][] = [[], []]
    const undone: Edit[][] = [[], []]
    let last = 'ab'
    const said: string[] = [String(seed)]
    for (let k = 0; k < 8; k++) {
      const u = k < 2 ? 0 : Math.floor(random() * 2)
      const { ed } = [r.a, r.b][u]
      // (typing does not go on with the step before)
      const top = (ed as unknown as { history: { t: number }[] }).history.at(-1)
      if (top) top.t = 0
      const w = k === 1 ? 0 : k ? random() : 1
      if (w < 0.25 && done[u].length) {
        const e = done[u].pop()!
        undone[u].push(e)
        e.on = false
        said.push(`${u} undo`)
        ed.undo()
      } else if (w < 0.5 && undone[u].length) {
        // (of what both took out, only the one who did so first knows)
        if ([...undone[u].at(-1)!.cut].some((i) => edits.some((e) => e.on && e.cut.has(i)))) break
        const e = undone[u].pop()!
        done[u].push(e)
        e.on = true
        said.push(`${u} redo`)
        ed.redo()
      } else {
        const list = there(order[0])
        let [bi, o] = [-1, 0]
        const places = list.flatMap((i, n) => {
          if (i.ch === '^' || i.ch === '[t]') [bi, o] = [bi + 1, 0]
          else o += i.ch.length
          return i.ch === '[t]' ? [] : [{ bi, o, n }]
        })
        const between = (a: { n: number }, f: { n: number }) => list.slice(a.n + 1, f.n + 1)
        const ranges = (ok: (l: string[]) => boolean) => places.flatMap((a, i) => places.slice(i + 1).filter((f) => ok(between(a, f).map((y) => y.ch))).map((f) => [a, f]))
        const inside = ranges((l) => l.length < 4 && !l.some((c) => c === '^' || c === '[t]'))
        const p = pick(places)
        const q = k ? random() : 0
        const some = () => pick([last, pick(['a', 'b', '😀', 'x']), 'ba'])
        const [[a, f], put] = ((): [typeof places, string] => {
          if (q < 0.25) return [pick(ranges((l) => l.includes('[t]'))) ?? [p, p], '']
          if (q < 0.45) return [pick(inside) ?? [p, p], '']
          if (q < 0.65) return [[p, p], some()]
          if (q < 0.8) return [pick(inside) ?? [p, p], some()]
          if (q < 0.9) return [[p, p], '^']
          return [pick(ranges((l) => l.join() === '^')) ?? [p, p], '']
        })()
        const cut = between(a, f)
        const sel = at(a.bi, a.o, f.bi, f.o)
        if (!put && !cut.length) {
          // (a look: the text stays)
          ed.input.lastSel = inside.length ? at(inside[0][0].bi, inside[0][0].o, inside[0][1].bi, inside[0][1].o) : sel
          if (q < 0.9) ed.toggle('b')
          else ed.toggleList('bullet')
        } else if (put === '^') opEnter(ed, sel)
        else if (put) opInsert(ed, sel, put)
        else opDelete(ed, sel)
        said.push(`${u} ${JSON.stringify([a.bi, a.o, f.bi, f.o])} ${put}`)
        const e: Edit = { on: true, cut: new Set(cut) }
        const items = [...put].map((ch): Item => ({ ch, by: e }))
        const next = list[f.n + 1]
        order[0].splice(order[0].indexOf(list[a.n]) + 1, 0, ...items)
        order[1].splice(next ? order[1].indexOf(next) : order[1].length, 0, ...items)
        if (cut.some((i) => i.ch !== '^' && i.ch !== '[t]')) last = cut.map((i) => i.ch).join('').replace(/\^|\[t\]/g, '')
        edits.push(e)
        done[u].push(e)
        undone[u] = []
      }
      const got = await r.shown()
      const wants = order.map(render)
      if (!wants.includes(got)) expect(`${said.join(', ')}: ${got}`).toBe(`${said.join(', ')}: ${wants[0]}`)
    }
    r.close()
  }
}, 120_000)

describe('what an op says its edit left, in no shape an editor gives it', () => {
  const odd: unknown[] = [{}, 'x', 7, null, [], [null], [-5, 1e9], [1e9, 1e9], [1.5, 2], [0, 0, {}], [0, 0, [1]], [0, 0, [0, 0, -1]], [0, 0, [], 1]]
  for (const t of ['text', 'paras', 'blocks'] as const)
    test(`${t}: the op is done as without it, on both sides`, async () => {
      const src = await bareDocx(doc('abc', '[t]', 'def', 'End'))
      for (const keep of odd) {
        const r = await two(src)
        const [p, tbl] = r.b.st.blocks
        if (p.t !== 'p' || tbl.t !== 'tbl') throw new Error('not the document meant')
        const op =
          t === 'text'
            ? { t, pid: p.pid, at: 1, del: 1, ins: [] }
            : t === 'paras'
              ? { t, before: [p.pid], next: [{ ...p, runs: [{ ...p.runs[0], text: 'ac' }], edited: true }] }
              : { t, before: [bkey(tbl)], prev: bkey(p), next: [] }
        await r.b.collab.session.submit({ ...op, keep } as never)
        expect(`${JSON.stringify(keep)}: ${await r.shown()}`).toBe(`${JSON.stringify(keep)}: ${t === 'blocks' ? 'abc | def | End' : 'ac | [t] | def | End'}`)
        r.close()
      }
    }, 60_000)
})

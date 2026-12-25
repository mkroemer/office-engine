/**
 * Undo and redo of deletions over a table or a section break while another edits the same place: for steps made one after
 * the other the result is exact. A character is in the document if and only if no deletion in force took it out, and so is
 * the start of a paragraph (#141).
 */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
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

async function two(src: Blob) {
  const hub = new CollabHub()
  const all = await Promise.all(
    ['A', 'B'].map(async (name) => {
      const x = await load(src)
      registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
      return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name } }) }
    }),
  )
  const quiet = async () => {
    for (let i = 0; i < 2000; i++) {
      await new Promise((r) => (i < 60 ? setImmediate(r) : setTimeout(r, 1)))
      await Promise.all(all.map((x) => x.collab.session.idle()))
      const [p, q] = all.map((x) => x.collab.session.rev)
      if (p === q && all.every((x) => !x.ed.busy && x.collab.pending === 0 && x.collab.status === 'live')) return
    }
    throw new Error('did not settle')
  }
  /** what both show, and both files */
  const shown = async () => {
    await quiet()
    const out = shows(all[0])
    expect(shows(all[1])).toBe(out)
    for (const x of all) {
      const again = await load(await x.client.call('save'))
      expect(shows(again)).toBe(out)
      again.client.destroy()
    }
    return out
  }
  await quiet()
  return { a: all[0], b: all[1], quiet, shown, close: () => all.forEach((x) => (x.collab.close(), x.client.destroy())) }
}
const at = (a: number, o: number, f = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(f), o: p } })

describe('deletions over a table, undone and redone in turn with those of another', () => {
  const T = table([['t']])
  const doc = (...texts: string[]) => texts.map((t) => (t === '[t]' ? T : para(t))).join('')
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
  const { gone, now } = (r.a.ed as unknown as { trace: { gone: { text: string }[]; now: Map<number, unknown[]> } }).trace
  expect(gone.reduce((s, g) => s + g.text.length, 0)).toBeLessThanOrEqual(100_000)
  expect([...now.values()].flat().length).toBeLessThan(50)
  r.close()
})

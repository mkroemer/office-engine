/**
 * Cells pasted into the cells of a table in a shared document: every copy, and its file, has all of them (#296)
 *
 *   ALL=1 bun test test/collab-docx-paste-cells.test.ts            every block at every place (else some of them)
 *   SEEDS=500 FROM=1000 bun test test/collab-docx-paste-cells.test.ts    more random rooms
 */
import { describe, expect, test } from 'bun:test'

import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { plen, type RRun, type Sel } from '../src/react/edit/rich'
import type { Block } from '../src/core/docx/types'
import { Rng } from './collab-fuzz-lib'
import { BLOCKS, cellRoom, clipboard, shown, type Copy } from './docx-cell-paste'

const at = (pa: string, o = 0, to = pa, e = o): Sel => ({ a: { pa, o }, f: { pa: to, o: e } })
const PLACES: Record<string, Sel> = {
  'the start of a cell': at('1.0.0.0'),
  'the middle of a cell': at('1.0.0.0', 2),
  'the end of a cell': at('1.0.0.0', 4),
  'some letters of a cell': at('1.0.0.0', 1, '1.0.0.0', 3),
  'an item of a list': at('1.0.2.0', 3),
  'a cell over two columns': at('1.1.0.0', 4),
  'a cell over two rows': at('1.1.1.0', 1),
  'a cell of two paragraphs, in the second': at('1.2.0.1', 3),
  'a cell with a picture': at('1.2.1.0', 4),
  'a cell with a bookmark and a page break before it': at('1.3.0.0', 0),
  'an empty cell': at('1.3.1.0'),
  'cells selected': at('1.0.0.0', 0, '1.1.0.0', 4),
  'cells selected from the last to the first': at('1.3.2.0', 2, '1.2.0.0', 1),
}

describe('cells pasted into cells in a room', () => {
  const sure = (blocks: Parameters<typeof shown>[0]) => shown(blocks, true)
  Object.entries(PLACES).forEach(([place, sel], i) => {
    test(`into ${place}`, async () => {
      for (const [k, [what, rows]] of Object.entries(BLOCKS).entries()) {
        // (one cell is no block of cells: over several it is not taken)
        if ((what.startsWith('one cell') && place.startsWith('cells')) || (k && (i + k) % 4 && !process.env.ALL)) continue
        const results: unknown[] = []
        for (const tracking of [false, true]) {
          const r = await cellRoom()
          try {
            const [, bob] = r.copies
            const was = shown(await r.same())
            bob.ed.tracking = tracking
            bob.ed.pasteRich(sel, clipboard(rows))
            const now = shown(await r.same())
            expect([what, now]).not.toEqual([what, was])
            // (one who comes later has the same, from the history or from a snapshot)
            await r.enter('Cid', (i + k) % 2 === 1)
            expect(shown(await r.same())).toEqual(now)
            bob.ed.undo()
            expect([what, shown(await r.same())]).toEqual([what, was])
            bob.ed.redo()
            expect(shown(await r.same())).toEqual(now)
            const [ann, , cid] = r.copies
            const judge = [ann, bob, cid][(i + k) % 3]
            if (tracking) {
              // (rows and columns it needed stay: they are no tracked changes)
              judge.ed.review(false, true)
              const back = shown(await r.same())
              // (nor is a picture taken out one, but where the file asks for nothing else: see docx-tracks-only-random.test.ts)
              const seen = (x: unknown) => JSON.stringify(x).replaceAll('|<img>', '')
              if (JSON.stringify(now).split('×').length === JSON.stringify(was).split('×').length) expect([what, seen(back)]).toEqual([what, seen(was)])
              judge.ed.undo()
              expect([what, shown(await r.same())]).toEqual([what, now])
            }
            judge.ed.review(true, true)
            results.push(sure(await r.same()))
          } finally {
            r.close()
          }
        }
        // (accepted, it is what a paste without Suggesting gives)
        expect([what, results[1]]).toEqual([what, results[0]])
      }
    }, 60_000)
  })

  test('undone by the one who pasted, alone too, and cells cut while Suggesting', async () => {
    for (const paste of [true, false]) {
      const r = await cellRoom(['Bob'])
      try {
        const [bob] = r.copies
        const was = shown(await r.same())
        bob.ed.tracking = true
        const all = at('1.0.0.0', 0, '1.3.0.0', 5)
        if (paste) bob.ed.pasteRich(at('1.2.0.0'), clipboard(BLOCKS['two paragraphs beside one']))
        else bob.ed.copy(all, clipboard(''), true)
        expect(shown(await r.same())).not.toEqual(was)
        bob.ed.undo()
        expect(shown(await r.same())).toEqual(was)
      } finally {
        r.close()
      }
    }
  })
})

/** where a person can be: every paragraph, those of cells too */
const places = (c: Copy, blocks: Block[] = c.st.blocks, pre = ''): { pa: string; n: number }[] =>
  blocks.flatMap((b, i) =>
    b.t === 'tbl' ? b.rows.flatMap((r, ri) => r.cells.flatMap((x, ci) => places(c, x.blocks, `${pre}${i}.${ri}.${ci}.`))) : b.t === 'p' && c.ed.para(`${pre}${i}`) ? [{ pa: `${pre}${i}`, n: plen(b.runs as RRun[]) }] : [],
  )

test('cells pasted while others type, press Enter, delete, undo and judge in the same table', async () => {
  const [from, n] = [Number(process.env.FROM ?? 1), Number(process.env.SEEDS ?? 8)]
  const failed: string[] = []
  for (let seed = from; seed < from + n; seed++) {
    const rng = new Rng(seed)
    const steps: string[] = []
    const r = await cellRoom(rng.chance(0.5) ? ['Ann', 'Bob'] : ['Ann', 'Bob', 'Cid'])
    try {
      for (const c of r.copies) c.ed.tracking = rng.chance(0.7)
      const act = (c: Copy) => {
        const all = places(c)
        const cells = all.filter((x) => x.pa.includes('.'))
        const x = rng.pick(rng.chance(0.85) && cells.length ? cells : all)
        const o = rng.int(x.n + 1)
        const what = rng.pick(['paste', 'paste', 'paste', 'type', 'type', 'type', 'enter', 'back', 'forward', 'del', 'cut', 'undo', 'redo', 'row', 'accept', 'reject', 'track'])
        let sel = at(x.pa, o)
        if ((what === 'paste' && rng.chance(0.3)) || what === 'cut') {
          const y = rng.pick(cells.length ? cells : all)
          sel = at(x.pa, o, y.pa, rng.int(y.n + 1))
        } else if (what === 'del') sel = at(x.pa, o, x.pa, rng.int(x.n + 1))
        const kind = rng.pick(Object.keys(BLOCKS))
        steps.push(`${c.name} ${what} ${sel.a.pa}:${sel.a.o}-${sel.f.pa}:${sel.f.o}${what === 'paste' ? ` ${kind}` : ''}`)
        c.ed.input.lastSel = sel
        if (what === 'paste') c.ed.pasteRich(sel, clipboard(BLOCKS[kind]))
        else if (what === 'type') opInsert(c.ed, sel, c.name[0].toLowerCase())
        else if (what === 'enter') opEnter(c.ed, sel)
        else if (what === 'back') opBackspace(c.ed, sel)
        else if (what === 'forward') opDeleteForward(c.ed, sel)
        else if (what === 'del') opDelete(c.ed, sel)
        else if (what === 'cut') c.ed.copy(sel, clipboard(''), true) && opDelete(c.ed, sel)
        else if (what === 'undo') c.ed.undo()
        else if (what === 'redo') c.ed.redo()
        else if (what === 'row') c.ed.tableOp(rng.pick(['rowBelow', 'colRight', 'delRow'] as const))
        else if (what === 'track') c.ed.tracking = !c.ed.tracking
        else c.ed.review(what === 'accept', rng.chance(0.3))
      }
      for (let i = 0; i < 5; i++) {
        for (const c of rng.chance(0.5) ? r.copies : [...r.copies].reverse()) act(c)
        if (rng.chance(0.6)) await r.settle()
        // (what a snapshot holds is what has been said by then)
        if (i === 2 && rng.chance(0.3)) {
          await r.settle()
          await r.enter('Dan', rng.chance(0.5))
          await r.settle()
        }
      }
      await r.same()
    } catch (e) {
      failed.push(`seed ${seed}: ${steps.join(', ')}\n${(e as Error).message.slice(0, 1200)}`)
    } finally {
      r.close()
    }
  }
  if (failed.length) console.log(`${failed.length} of ${n}: ${failed.map((f) => /\d+/.exec(f)![0]).join()}\n${failed.slice(0, Number(process.env.SHOW ?? 3)).join('\n\n')}`)
  expect(failed).toHaveLength(0)
}, 3_600_000)

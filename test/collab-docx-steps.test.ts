/**
 * What the ops of a shared DOCX say of the steps they are (#477): each has a name, the step of the history knows it, and
 * one moved past another says which of its text the other had taken out already.
 */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { DocxCollab, type DocxOp } from '../src/collab/docx'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Inline } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'

type Text = Extract<DocxOp, { t: 'text' }>
const splice = (id: string, at: number, del: number, ins = ''): Text => ({ t: 'text', pid: 1, id, at, del, ins: ins ? ([{ t: 'text', text: ins }] as Inline[]) : [] })
const over = (op: DocxOp, prior: DocxOp) => new DocxCollab({} as DocumentClient).transform(op, prior) as Text

describe('collab docx: what an op says of the text others took out', () => {
  test('text two deleted at the same moment: the later op says which of it, by the numbers it had in both', () => {
    // 'abcdef': A takes out 'bcd', B 'cde'
    const b = over(splice('B', 2, 3), splice('A', 1, 3))
    expect([b.at, b.del]).toEqual([1, 1])
    expect(b.also).toEqual([['A', 1, 0, 2]])
  })

  test('past two: what is left keeps the numbers it had when the op was made', () => {
    // 'abcdef': A takes out 'b', C 'd' of 'acdef', B had taken out 'bcde'
    const b = over(over(splice('B', 1, 4), splice('A', 1, 1)), splice('C', 2, 1))
    expect(b.also).toEqual([['A', 0, 0, 1], ['C', 0, 2, 1]])
    expect(b.del).toBe(2)
    // D takes out 'e' of 'acef': the fourth of B's, though the second it has left
    expect(over(b, splice('D', 2, 1)).also?.[2]).toEqual(['D', 0, 3, 1])
  })

  test('typed in text another deleted: after which of its characters', () => {
    expect(over(splice('B', 3, 0, 'x'), splice('A', 1, 4)).in).toEqual(['A', 1])
    // (at its start it is after what is there still)
    expect(over(splice('B', 1, 0, 'x'), splice('A', 1, 4)).in).toBeUndefined()
  })

  test('an op of which nothing is left still says it', () => {
    const b = over(splice('B', 1, 2), splice('A', 0, 4))
    expect(b).toEqual({ ...splice('B', 0, 0), also: [['A', 1, 0, 2]] })
  })

  test('every deletion of a text by two, moved past the other: each character has one number', () => {
    const n = 5
    for (let i = 0; i < n; i++)
      for (let j = i + 1; j <= n; j++)
        for (let x = 0; x < n; x++)
          for (let y = x + 1; y <= n; y++) {
            const b = over(splice('B', x, y - x), splice('A', i, j - i))
            const both = Array.from({ length: n }, (_, c) => c).filter((c) => c >= i && c < j && c >= x && c < y)
            expect((b.also ?? []).flatMap(([, k, own, m]) => Array.from({ length: m }, (_, z) => [k + z + i, own + z + x]))).toEqual(both.map((c) => [c, c]))
          }
  })

  test('numbers of a peer that make no sense are as if they were not said, and count for no work', () => {
    const wild = { ...splice('A', 0, 2 ** 40), also: [['Q', 0, 0, 2 ** 50]], in: ['Q', -1] } as unknown as DocxOp
    expect(over(splice('B', 0, 2 ** 40), wild).del).toBe(0)
    // (an op that is none at all, met while an own one is on its way)
    for (const odd of [7, 'x']) expect(over(splice('B', 1, 2), odd as unknown as DocxOp)).toEqual(splice('B', 1, 2))
    for (const also of [7, [[]], [['Q', 'x', 0, 1]], [['Q', 0, 0, NaN]]]) expect(() => over({ ...splice('B', 1, 2), also } as unknown as DocxOp, splice('A', 0, 4))).not.toThrow()
  })
})

async function open(src: Blob, hub: CollabHub) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  registerHost(client, 'docx', { editor: ed, st })
  return { client, st, ed, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name: 'A' } }) }
}
const at = (a: number, o: number, b = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(b), o: p } })
type Step = { ids?: string[] }

describe('collab docx: the ops a step of the history was made by', () => {
  const pair = async (body: string, run: (a: Awaited<ReturnType<typeof open>>, b: Awaited<ReturnType<typeof open>>, quiet: () => Promise<void>) => Promise<void>) => {
    const [src, hub] = [await bareDocx(body), new CollabHub()]
    const cs = [await open(src, hub), await open(src, hub)]
    const quiet = async () => {
      for (let i = 0; i < 2000; i++) {
        await new Promise((r) => setTimeout(r, 1))
        if (cs.every((c) => !c.collab.pending && c.collab.status === 'live' && !c.ed.busy) && cs[0].collab.session.rev === cs[1].collab.session.rev) return
      }
      throw new Error('no settle')
    }
    await quiet()
    await run(cs[0], cs[1], quiet)
    for (const c of cs) c.collab.close(), c.client.destroy()
  }
  const steps = (ed: DocxEditor) => (ed as unknown as { history: Step[] }).history
  const ops = (c: Awaited<ReturnType<typeof open>>) => c.collab.session.context().flatMap((e) => e.ops as DocxOp[])

  test('typing that goes on is one step of several ops, an Enter and a deletion over a table one each', async () => {
    await pair(para('Alpha') + table([['t']]) + para('Beta'), async (a, _, quiet) => {
      opInsert(a.ed, at(0, 0), 'x', { label: 'type' })
      opInsert(a.ed, at(0, 1), 'y', { label: 'type' })
      opEnter(a.ed, at(0, 3))
      opDelete(a.ed, at(1, 1, 3, 2))
      await quiet()
      const names = ops(a).map((o) => (o as { id?: string }).id!)
      expect(new Set(names).size).toBe(4)
      expect(steps(a.ed).map((e) => e.ids)).toEqual([names.slice(0, 2), [names[2]], [names[3]]])
    })
  })

  test('a deletion over a table in equal letters: the one it took out, not the last of them', async () => {
    await pair(para('aa') + table([['t']]) + para('ab'), async (a, b, quiet) => {
      // the second 'a' of the first paragraph; at the same moment the other takes out the first of the last one
      opDelete(b.ed, at(2, 0, 2, 1))
      opDelete(a.ed, at(0, 1, 2, 0))
      await quiet()
      expect(ops(a).map((o) => (o as { also?: unknown[] }).also)).toEqual([undefined, undefined])
    })
  })

  test('two deletions over the same paragraphs: the later one says what of its text was gone, both copies alike', async () => {
    await pair(['Alpha', 'Beta', 'Gamma'].map((t) => para(t)).join(''), async (a, b, quiet) => {
      // 'lpha¶Be' and 'eta¶Gam'
      opDelete(a.ed, at(0, 1, 1, 2))
      opDelete(b.ed, at(1, 1, 2, 3))
      await quiet()
      const [first, second] = ops(a) as { id: string; also?: unknown[] }[]
      // (of 'l','p','h','a','¶','B','e' the last is the first of 'e','t','a','¶','G','a','m')
      expect(second.also).toEqual([[first.id, 6, 0, 1]])
      expect(ops(b)).toEqual(ops(a))
    })
  })
})

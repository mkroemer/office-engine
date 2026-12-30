/**
 * Someone else joins or splits the paragraph a person's caret is in, puts a table in it or takes text out around it
 * (#430): the caret stays at the text it stands in, and what is typed next goes there, in every copy and in the file.
 */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opEnter, opInsert, opInsertRuns } from '../src/react/edit/input'
import { plen, runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'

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
  const collab = startCollab(x.client, { transport: new MemoryTransport(hub, () => wire.ms), room: 'd', user: { name } })
  return { ...x, wire, collab }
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

const textOf = (b: Paragraph) => runsText(b.runs as RRun[])
const said = (blocks: Block[]): string[] =>
  blocks.map((b) => (b.t === 'p' ? (b.pb ? '^' : '') + textOf(b) : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => said(c.blocks).join('/')).join(',')).join(';')}]` : b.t))
const xmlOf = async (file: Blob) => new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(file))).bytes('word/document.xml'))

const at = (a: number, o: number, b = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(b), o: p } })
const line = (t: string) => [{ t: 'text', text: t } as unknown as RRun & Inline]
const body = (...texts: string[]) => texts.map((t) => para(t)).join('')

type Step = (c: Copy) => void
const caret = (sel: Sel): Step => (c) => void (c.ed.input.lastSel = sel)
/** letters typed one after the other where the caret is, as the keyboard does */
const type = (t: string): Step => (c) => {
  for (const ch of t) {
    opInsert(c.ed, c.ed.input.lastSel!, ch)
    // (what the view does with it)
    c.ed.input.lastSel = c.ed.pendingSel
  }
}
const enter = (p: number, o: number): Step => (c) => opEnter(c.ed, at(p, o))
const back = (p: number): Step => (c) => opBackspace(c.ed, at(p, 0))
const del = (a: number, o: number, b: number, p: number): Step => (c) => opDelete(c.ed, at(a, o, b, p))
const put = (p: number, o: number, t: string): Step => (c) => opInsert(c.ed, at(p, o), t)
const paste = (p: number, o: number, ...ls: string[]): Step => (c) => opInsertRuns(c.ed, at(p, o), ls.map(line))
const html = (p: number, o: number, t: string): Step => (c) => c.ed.pasteRich(at(p, o), { files: [], getData: (k: string) => (k === 'text/html' ? t : '') } as unknown as DataTransfer)
const all = (...steps: Step[]): Step => (c) => steps.forEach((s) => s(c))

/** the document with `|` where the caret is (`<` and `>` around a selection) */
function shown(c: Copy): string[] {
  const { a, f } = c.ed.input.lastSel!
  const [s, e] = c.ed.cmp(a.pa, f.pa) < 0 || (a.pa === f.pa && a.o <= f.o) ? [a, f] : [f, a]
  const mark = (pa: string, t: string) => {
    const one = s.pa === e.pa && s.o === e.o
    const ms = [...(pa === s.pa ? [[s.o, one ? '|' : '<'] as const] : []), ...(pa === e.pa && !one ? [[e.o, '>'] as const] : [])]
    return ms.reduceRight((x, [o, m]) => x.slice(0, o) + m + x.slice(o), t)
  }
  return c.st.blocks.map((b, i) => (b.t === 'p' ? (b.pb ? '^' : '') + mark(String(i), textOf(b)) : `[${b.t}]`))
}

async function room(doc: string, run: (a: Copy, b: Copy) => Promise<void>) {
  const hub = new CollabHub()
  const src = await bareDocx(doc)
  const cs = [await join(hub, 'Ann', src), await join(hub, 'Bob', src)]
  await settle(cs)
  try {
    await run(cs[0], cs[1])
  } finally {
    for (const c of cs) {
      c.collab.close()
      c.client.destroy()
    }
  }
}

/** both copies and both saved files hold `want` */
async function same(a: Copy, b: Copy, want: string[]) {
  const files: string[] = []
  for (const c of [a, b]) {
    expect(said(c.st.blocks)).toEqual(want)
    const file = await c.client.call('save')
    const again = await load(file)
    expect(said(again.st.blocks)).toEqual(want)
    again.client.destroy()
    files.push(await xmlOf(file))
  }
  expect(files[1]).toBe(files[0])
}

/** Bob's selection is `sel`; Ann does `ann`; then his is `sees`, and `Q` typed there gives `want` */
function then(name: string, doc: string, sel: Sel, ann: Step, sees: string[], want: string[]) {
  test(name, async () => {
    await room(doc, async (a, b) => {
      caret(sel)(b)
      ann(a)
      await settle([a, b])
      expect(shown(b)).toEqual(sees)
      type('Q')(b)
      await settle([a, b])
      await same(a, b, want)
    })
  })
}

/**
 * Bob types `xy` at `sel` and Ann does `ann` at the same moment, whoever's is first at the hub; then Bob types on: his
 * letters are one word
 */
function race(name: string, doc: string, sel: Sel, ann: Step, want: string[]) {
  for (const first of ['Ann', 'Bob'])
    test(`${name} (${first}'s first)`, async () => {
      await room(doc, async (a, b) => {
        a.wire.ms = first === 'Ann' ? 1 : 15
        b.wire.ms = first === 'Ann' ? 15 : 1
        caret(sel)(b)
        ann(a)
        type('xy')(b)
        // (typed on while things are on their way, and after)
        await sleep(8)
        type('z')(b)
        await sleep(12)
        type('v')(b)
        await settle([a, b])
        type('w')(b)
        await settle([a, b])
        await same(a, b, want)
      })
    })
}

const TWO = body('Alpha one', 'Beta two', 'End')
const TABLE = '<table><tr><td>c</td></tr></table>'

describe('collab docx: the caret when somebody else changes its paragraph (#430)', () => {
  then('its paragraph is joined to the one before', TWO, at(1, 4), back(1), ['Alpha oneBeta| two', 'End'], ['Alpha oneBetaQ two', 'End'])
  then('… the caret at its start', TWO, at(1, 0), back(1), ['Alpha one|Beta two', 'End'], ['Alpha oneQBeta two', 'End'])
  then('… the caret in the one before', TWO, at(0, 5), back(1), ['Alpha| oneBeta two', 'End'], ['AlphaQ oneBeta two', 'End'])
  then('it is split before the caret', body('HelloWorld'), at(0, 8), enter(0, 5), ['Hello', 'Wor|ld'], ['Hello', 'WorQld'])
  then('… behind the caret', body('HelloWorld'), at(0, 2), enter(0, 5), ['He|llo', 'World'], ['HeQllo', 'World'])
  then('… at the caret', body('HelloWorld'), at(0, 5), enter(0, 5), ['Hello|', 'World'], ['HelloQ', 'World'])
  then('… at its start, with the caret there: it goes on with the text', body('One', 'World'), at(1, 0), enter(1, 0), ['One', '', '|World'], ['One', '', 'QWorld'])
  then('… at its end, with the caret there', body('One', 'World'), at(0, 3), enter(0, 3), ['One|', '', 'World'], ['OneQ', '', 'World'])
  then('split twice', body('abcdef'), at(0, 5), all(enter(0, 2), enter(1, 2)), ['ab', 'cd', 'e|f'], ['ab', 'cd', 'eQf'])
  then('split and joined again', body('abcdef'), at(0, 5), all(enter(0, 2), back(1)), ['abcde|f'], ['abcdeQf'])
  then('lines pasted before it', body('HelloWorld'), at(0, 8), paste(0, 5, '1', '2', '3'), ['Hello1', '2', '3Wor|ld'], ['Hello1', '2', '3WorQld'])
  then('text taken out from the paragraph before to behind the caret', TWO, at(1, 4), del(0, 5, 1, 6), ['Alpha|wo', 'End'], ['AlphaQwo', 'End'])
  then('a table put in the paragraph before the caret', body('HelloWorld', 'End'), at(0, 8), html(0, 5, TABLE), ['Hello', '[tbl]', 'Wor|ld', 'End'], ['Hello', '[c]', 'WorQld', 'End'])
  then('letters equal to those at the caret typed before it', body('aaaa'), at(0, 2), put(0, 0, 'aa'), ['aaaa|aa'], ['aaaaQaa'])
  then('a selection over the join', TWO, at(0, 6, 1, 4), back(1), ['Alpha <oneBeta> two', 'End'], ['Alpha Q two', 'End'])
  then('a selection split in the middle', body('HelloWorld'), at(0, 3, 0, 8), enter(0, 5), ['Hel<lo', 'Wor>ld'], ['HelQld'])
  then('a selection that begins where the Enter is: not the end of the line before', body('HelloWorld'), at(0, 5, 0, 10), enter(0, 5), ['Hello', '<World>'], ['Hello', 'Q'])
  then('… nor what is typed there, chosen from its end', body('HelloWorld'), at(0, 10, 0, 5), put(0, 5, ', '), ['Hello, <World>'], ['Hello, Q'])

  test('a paragraph a page break cuts, joined to the one before: the caret stays in its part', async () => {
    const CUT = '<w:p><w:r><w:t>One</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>Two</w:t></w:r></w:p>'
    await room(para('Zero') + CUT + para('End'), async (a, b) => {
      caret(at(2, 2))(b)
      back(1)(a)
      await settle([a, b])
      expect(shown(b)).toEqual(['ZeroOne', '^Tw|o', 'End'])
      type('Q')(b)
      await settle([a, b])
      await same(a, b, ['ZeroOne', '^TwQo', 'End'])
    })
  })

  test('Ann undoes the join, and does it again: the caret goes along each time', async () => {
    await room(TWO, async (a, b) => {
      caret(at(1, 4))(b)
      back(1)(a)
      await settle([a, b])
      expect(shown(b)).toEqual(['Alpha oneBeta| two', 'End'])
      a.ed.undo()
      await settle([a, b])
      expect(shown(b)).toEqual(['Alpha one', 'Beta| two', 'End'])
      a.ed.redo()
      await settle([a, b])
      type('Q')(b)
      await settle([a, b])
      await same(a, b, ['Alpha oneBetaQ two', 'End'])
      b.ed.undo()
      await settle([a, b])
      await same(a, b, ['Alpha oneBeta two', 'End'])
    })
  })

  test('the row the caret is in is deleted: the caret is in the document still', async () => {
    await room(para('One') + table([['a', 'b'], ['c', 'd']]) + para('End'), async (a, b) => {
      b.ed.input.lastSel = { a: { pa: '1.1.0.0', o: 1 }, f: { pa: '1.1.0.0', o: 1 } }
      a.ed.input.lastSel = { a: { pa: '1.1.0.0', o: 0 }, f: { pa: '1.1.0.0', o: 0 } }
      a.ed.tableOp('delRow')
      await settle([a, b])
      type('Q')(b)
      await settle([a, b])
      expect(said(b.st.blocks).join().split('Q').length).toBe(2)
      await same(a, b, said(b.st.blocks))
    })
  })

  test('an operation no client makes is left out, and what comes after it is applied', async () => {
    await room(TWO, async (a, b) => {
      caret(at(1, 4))(b)
      const pid = (a.st.blocks[1] as Paragraph).pid
      for (const op of [{ t: 'paras', before: [pid] }, { t: 'blocks', before: [{ p: pid }] }, { t: 'text', pid }, null]) a.collab.session.push(op, null)
      back(1)(a)
      await settle([a, b])
      expect(shown(b)).toEqual(['Alpha oneBeta| two', 'End'])
    })
  })

  race('typing in a paragraph joined to the one before', TWO, at(1, 4), back(1), ['Alpha oneBetaxyzvw two', 'End'])
  race('typing at the start of one', TWO, at(1, 0), back(1), ['Alpha onexyzvwBeta two', 'End'])
  race('typing in a paragraph split before it', body('HelloWorld'), at(0, 8), enter(0, 5), ['Hello', 'Worxyzvwld'])
  race('typing in a paragraph split behind it', body('HelloWorld'), at(0, 2), enter(0, 5), ['Hexyzvwllo', 'World'])
  race('typing where it is split', body('HelloWorld'), at(0, 5), enter(0, 5), ['Helloxyzvw', 'World'])
  race('typing after lines pasted', body('HelloWorld'), at(0, 8), paste(0, 5, '1', '2'), ['Hello1', '2Worxyzvwld'])
  race('typing after a table pasted', body('HelloWorld', 'End'), at(0, 8), html(0, 5, TABLE), ['Hello', '[c]', 'Worxyzvwld', 'End'])
  race('typing in text taken out', TWO, at(1, 4), del(0, 5, 1, 6), ['Alphaxyzvwwo', 'End'])

  test("who has no caret gets none from someone else's edit: the next key does nothing", async () => {
    const newTable: Step = (c) => {
      c.ed.input.lastSel = at(1, 0)
      c.ed.insertTable(2, 2)
    }
    const steps: Record<string, Step> = { typed: put(1, 2, 'x'), enter: enter(1, 2), joined: back(1), 'a table': newTable }
    for (const [name, step] of Object.entries(steps))
      await room(body('First line', 'Second line', 'Third line'), async (a, b) => {
        step(a)
        await settle([a, b])
        expect([name, b.ed.input.caret, b.ed.pendingSel]).toEqual([name, null, null])
      })
  })

  test('random changes of both: what Bob types letter by letter is one word', async () => {
    const seeds = Number(process.env.CARET_SEEDS ?? 40)
    for (let seed = 1; seed <= seeds; seed++) {
      let s = seed * 7919
      const rand = (n: number) => Math.floor(((s = (s * 1103515245 + 12345) % 2147483648) / 2147483648) * n)
      await room(body('abcdefgh', 'ijklmnop', 'qrstuvwx'), async (a, b) => {
        a.wire.ms = 1 + rand(6)
        b.wire.ms = 1 + rand(6)
        caret(at(1, 3))(b)
        for (const ch of 'WORD12') {
          type(ch)(b)
          for (let k = rand(3); k > 0; k--) {
            const p = rand(a.st.blocks.length)
            const len = plen((a.st.blocks[p] as Paragraph).runs as RRun[])
            const x = rand(3)
            if (x === 0) enter(p, rand(len + 1))(a)
            else if (x === 1 && p) back(p)(a)
            else put(p, rand(len + 1), '.')(a)
          }
          await sleep(rand(8))
        }
        await settle([a, b])
        const text = said(b.st.blocks)
        expect(said(a.st.blocks)).toEqual(text)
        // (an Enter or a point of Ann's may be in the middle of it, where it stood between two letters)
        expect([seed, text.join('').replaceAll('.', '')]).toEqual([seed, 'abcdefghijkWORD12lmnopqrstuvwx'])
      })
    }
  }, 60_000)
})

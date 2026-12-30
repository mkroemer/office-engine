/**
 * A link asked for, or a comment begun, in a document that goes on changing, by others (#413) or by the one who asks
 * (#1175): it goes to the text that was selected, where that is by then; to nothing once that text is gone.
 */
import { expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'
import { Rng } from './collab-fuzz-lib'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
async function join(hub: CollabHub | null, name: string, src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  registerHost(client, 'docx', { editor: ed, st })
  return { client, st, ed, collab: hub ? startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'd', user: { name } }) : null }
}
/** who changes the document while the link is asked for */
const WHO = ['another', 'the same one, in a room', 'the same one, alone'] as const
/** the copy the link is asked for in, and the one that is changed */
async function two(who: (typeof WHO)[number], src: Blob): Promise<[Copy, Copy, Copy[]]> {
  const hub = who === 'the same one, alone' ? null : new CollabHub()
  const a = await join(hub, 'Ann', src)
  const b = hub ? await join(hub, 'Bo', src) : a
  await settle([a, b])
  return [a, who === 'another' ? b : a, hub ? [a, b] : [a]]
}
const close = (all: Copy[]) => {
  for (const c of all) (c.collab?.close(), c.client.destroy())
}
type Copy = Awaited<ReturnType<typeof join>>
async function settle(cs: Copy[]) {
  for (let i = 0; i < 500; i++) {
    await sleep(2)
    await Promise.all(cs.map((c) => c.collab?.session.idle()))
    if (cs.every((c) => !c.ed.busy && (!c.collab || (c.collab.pending === 0 && c.collab.status === 'live'))) && new Set(cs.map((c) => c.collab?.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}
const at = (a: number, o: number, b = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(b), o: p } })
/** the steps Undo has (made older than they are, what is typed next is one of its own) */
const stepsOf = (c: Copy) => (c.ed as unknown as { history: { t: number }[] }).history
/** each paragraph, its links in brackets */
const said = (blocks: Block[]): string[] =>
  blocks.map((b) => (b.t === 'p' ? (b.runs as RRun[]).map((r) => { const h = (r as { href?: string }).href; return h ? `[${runsText([r])}](${h})` : runsText([r]) }).join('').replace(/\]\(([^)]*)\)\[(?=[^\]]*\]\(\1\))/g, '') : b.t === 'tbl' ? `|${b.rows.map((r) => r.cells.map((c) => said(c.blocks).join('/')).join(',')).join(';')}|` : b.t))

const URL = 'https://site.test'
const LINKED = `<w:p><w:hyperlink w:anchor="old"><w:r><w:t>TARGET</w:t></w:r></w:hyperlink><w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>`
/** what is at `from`, copied and pasted at `to` */
const paste = (c: Copy, from: Sel, to: Sel) => {
  const data = new Map<string, string>()
  const dt = { files: [], getData: (t: string) => data.get(t) ?? '', setData: (t: string, v: string) => void data.set(t, v) } as unknown as DataTransfer
  c.ed.input.lastSel = from
  c.ed.copy(from, dt, false)
  c.ed.pasteRich(to, dt)
}
/** a paragraph a page break cuts, between another and a table */
const CUT = para('intro') + `<w:p><w:r><w:t>abc</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>TARGET</w:t></w:r></w:p>` + table([['nop', 'qrs']]) + para('012345')
type Case = { body: string; sel: Sel; then: (b: Copy) => unknown; want: string[] | null; url?: string | null }
const cases: Record<string, Case> = {
  'typed in front of it': { body: para('TARGET'), sel: at(0, 0, 0, 6), then: (b) => opInsert(b.ed, at(0, 0), 'new words '), want: [`new words [TARGET](${URL})`] },
  'typed after it': { body: para('TARGET'), sel: at(0, 0, 0, 6), then: (b) => opInsert(b.ed, at(0, 6), ' more'), want: [`[TARGET](${URL}) more`] },
  'typed in it': { body: para('TARGET'), sel: at(0, 0, 0, 6), then: (b) => opInsert(b.ed, at(0, 3), 'xx'), want: [`[TARxxGET](${URL})`] },
  'the selection made backwards': { body: para('a TARGET'), sel: { a: { pa: '0', o: 8 }, f: { pa: '0', o: 2 } }, then: (b) => opInsert(b.ed, at(0, 2), 'new '), want: [`a new [TARGET](${URL})`] },
  'a paragraph put in before': { body: para('one') + para('TARGET'), sel: at(1, 0, 1, 6), then: (b) => opEnter(b.ed, at(0, 1)), want: ['o', 'ne', `[TARGET](${URL})`] },
  'Enter in it': { body: para('TARGET'), sel: at(0, 0, 0, 6), then: (b) => opEnter(b.ed, at(0, 3)), want: [`[TAR](${URL})`, `[GET](${URL})`] },
  'the start of it deleted': { body: para('a TARGET z'), sel: at(0, 2, 0, 8), then: (b) => opDelete(b.ed, at(0, 0, 0, 5)), want: [`[GET](${URL}) z`] },
  'all of it deleted': { body: para('a TARGET z'), sel: at(0, 2, 0, 8), then: (b) => opDelete(b.ed, at(0, 1, 0, 8)), want: null },
  'its paragraph deleted': { body: para('one') + para('TARGET') + para('end'), sel: at(1, 0, 1, 6), then: (b) => opDelete(b.ed, at(0, 3, 1, 6)), want: null },
  'written over': { body: para('a TARGET z'), sel: at(0, 2, 0, 8), then: (b) => { opDelete(b.ed, at(0, 2, 0, 8)); opInsert(b.ed, at(0, 2), 'other') }, want: null },
  'of three paragraphs the first deleted': { body: para('one') + para('two') + para('three') + para('end'), sel: at(0, 0, 2, 5), then: (b) => opDelete(b.ed, at(0, 0, 1, 0)), want: [`[two](${URL})`, `[three](${URL})`, 'end'] },
  'a caret, the address put in there': { body: para('a z'), sel: at(0, 2), then: (b) => opInsert(b.ed, at(0, 0), 'new '), want: [`new a [${URL}](${URL})z`] },
  'a caret in a link, words before it': { body: LINKED, sel: at(0, 3), then: (b) => opInsert(b.ed, at(0, 0), 'new '), want: [`new [TARGET](${URL}) after`] },
  'a caret in a link that is deleted': { body: LINKED, sel: at(0, 3), then: (b) => opDelete(b.ed, at(0, 0, 0, 6)), want: null },
  'a link taken off, words before it': { body: LINKED, sel: at(0, 3), url: null, then: (b) => opInsert(b.ed, at(0, 0), 'new '), want: ['new TARGET after'] },
  'a table put in the middle of it': { body: para('one') + para('two') + para('end'), sel: at(0, 1, 1, 3), then: (b) => { b.ed.input.lastSel = at(0, 1); b.ed.insertTable(1, 1); opInsert(b.ed, { a: { pa: '1.0.0.0', o: 0 }, f: { pa: '1.0.0.0', o: 0 } }, 'cell') }, want: [`o[ne](${URL})`, `|[cell](${URL})|`, `[two](${URL})`, 'end'] },
  'in a table, words in another cell': { body: table([['a', 'TARGET']]) + para('end'), sel: { a: { pa: '0.0.1.0', o: 0 }, f: { pa: '0.0.1.0', o: 6 } }, then: (b) => { opInsert(b.ed, { a: { pa: '0.0.1.0', o: 0 }, f: { pa: '0.0.1.0', o: 0 } }, 'x '); opEnter(b.ed, at(1, 1)) }, want: [`|a,x [TARGET](${URL})|`, 'e', 'nd'] },
}
/** (and what is not of the text a link can be asked for in one step of another's) */
const edits: Record<string, Case> = {
  'typed over': { body: para('This document shows it'), sel: at(0, 0, 0, 19), then: (b) => opInsert(b.ed, at(0, 0, 0, 19), 'The budget was cut; see the appendix for losses'), want: null },
  'typed over with more than it': { body: para('one TARGET two'), sel: at(0, 4, 0, 10), then: (b) => opInsert(b.ed, at(0, 2, 0, 12), 'TARGET'), want: null },
  'typed over with a letter of its own': { body: para('one TARGET two'), sel: at(0, 4, 0, 10), then: (b) => { opInsert(b.ed, at(0, 4, 0, 10), 'T'); opInsert(b.ed, at(0, 5), 'EA') }, want: null },
  'a word of it typed over': { body: para('one TARGET two'), sel: at(0, 4, 0, 14), then: (b) => opInsert(b.ed, at(0, 4, 0, 10), 'other'), want: ['one [other two]'] },
  'like text typed before it': { body: para('aaaa'), sel: at(0, 2, 0, 4), then: (b) => opInsert(b.ed, at(0, 2), 'aa'), want: ['aaaa[aa]'] },
  'like text deleted before it': { body: para('aaaaTARGET'), sel: at(0, 2, 0, 10), then: (b) => opDelete(b.ed, at(0, 0, 0, 2)), want: ['[aaTARGET]'] },
  'deleted, and brought back': { body: para('a TARGET z'), sel: at(0, 2, 0, 8), then: (b) => { opDelete(b.ed, at(0, 2, 0, 8)); b.ed.undo() }, want: null },
  'words before it, and undone': { body: para('a TARGET z'), sel: at(0, 2, 0, 8), then: (b) => { opInsert(b.ed, at(0, 0), 'TAR '); b.ed.undo(); b.ed.redo() }, want: ['TAR a [TARGET] z'] },
  'joined to the paragraph before': { body: para('one') + para('TARGET z'), sel: at(1, 0, 1, 6), then: (b) => opDelete(b.ed, at(0, 3, 1, 0)), want: ['one[TARGET] z'] },
  'a table put in before it in its paragraph': { body: para('one TARGET') + para('end'), sel: at(0, 4, 0, 10), then: (b) => { b.ed.input.lastSel = at(0, 0); b.ed.insertTable(1, 1) }, want: ['one [TARGET]'] },
  'its row moved down by another': { body: table([['a', 'b'], ['TARGET', 'c']]) + para('end'), sel: { a: { pa: '0.1.0.0', o: 0 }, f: { pa: '0.1.0.0', o: 6 } }, then: (b) => { b.ed.input.lastSel = { a: { pa: '0.0.0.0', o: 0 }, f: { pa: '0.0.0.0', o: 0 } }; b.ed.tableOp('rowAbove') }, want: ['[TARGET]'] },
  'its row deleted': { body: table([['a', 'b'], ['TARGET', 'c']]) + para('end'), sel: { a: { pa: '0.1.0.0', o: 0 }, f: { pa: '0.1.0.0', o: 6 } }, then: (b) => { b.ed.input.lastSel = { a: { pa: '0.1.0.0', o: 0 }, f: { pa: '0.1.0.0', o: 0 } }; b.ed.tableOp('delRow') }, want: null },
  'after a page break, deleted to a place behind a table': { body: CUT, sel: at(2, 0, 2, 6), then: (b) => opDelete(b.ed, at(1, 0, 4, 1)), want: null },
  'after a page break, its start deleted from before': { body: CUT, sel: at(2, 0, 2, 6), then: (b) => opDelete(b.ed, at(0, 2, 2, 2)), want: ['[RGET]'] },
  'after a page break, its end deleted with a table': { body: CUT, sel: at(2, 0, 2, 6), then: (b) => opDelete(b.ed, at(2, 4, 4, 1)), want: ['[TARG]'] },
  'after a table and a page break, its start deleted from before': { body: para('intro') + table([['nop', 'qrs']]) + CUT.slice(CUT.indexOf('</w:p>') + 6), sel: at(3, 0, 3, 6), then: (b) => opDelete(b.ed, at(0, 2, 3, 2)), want: ['[RGET]'] },
  'after a page break that is deleted': { body: CUT, sel: at(2, 0, 2, 6), then: (b) => opDelete(b.ed, at(1, 3, 2, 0)), want: ['[TARGET]'] },
  'after a page break, text and a table pasted behind it': { body: CUT, sel: at(2, 0, 2, 4), then: (b) => paste(b, at(1, 1, 4, 2), at(2, 5)), want: ['[TARG]'] },
  'text and a table pasted before it': { body: para('one TARGET two') + table([['a', 'b']]) + para('end'), sel: at(0, 4, 0, 10), then: (b) => paste(b, at(0, 12, 2, 1), at(0, 2)), want: ['[TARGET]'] },
  'text and a table pasted behind it': { body: para('one TARGET two') + table([['a', 'b']]) + para('end'), sel: at(0, 4, 0, 10), then: (b) => paste(b, at(0, 12, 2, 1), at(0, 12)), want: ['[TARGET]'] },
  'a heading, a table and text pasted behind it': { body: para('one TARGET two') + para('Head', '<w:pStyle w:val="Heading1"/>') + table([['a', 'b']]) + para('end'), sel: at(0, 4, 0, 10), then: (b) => paste(b, at(1, 1, 3, 1), at(0, 12)), want: ['[TARGET]'] },
  'made bold': { body: para('a TARGET z'), sel: at(0, 2, 0, 8), then: (b) => { b.ed.input.lastSel = at(0, 0, 0, 10); b.ed.toggle('b') }, want: ['a [TARGET] z'] },
  'in capitals': { body: para('a target z'), sel: at(0, 2, 0, 8), then: (b) => { b.ed.input.lastSel = at(0, 2, 0, 8); b.ed.setCase('upper') }, want: ['a [TARGET] z'] },
  'words at both its ends replaced at once': { body: para('Acme shall pay the fee to Acme'), sel: at(0, 0, 0, 30), then: (b) => b.ed.replaceAll([{ pa: '0', a: 0, b: 4 }, { pa: '0', a: 26, b: 30 }], 'Globex Corporation'), want: ['[Globex Corporation shall pay the fee to Globex Corporation]'] },
  'words at both its ends suggested to go, and accepted': { body: para('one two three'), sel: at(0, 0, 0, 13), then: (b) => { b.ed.tracking = true; opDelete(b.ed, at(0, 0, 0, 4)); opDelete(b.ed, at(0, 7, 0, 13)); b.ed.review(true, true) }, want: ['[two]'] },
  'words suggested in it, and rejected': { body: para('one two three'), sel: at(0, 0, 0, 13), then: (b) => { b.ed.tracking = true; opInsert(b.ed, at(0, 12), 'xx'); opInsert(b.ed, at(0, 1), 'xx'); b.ed.review(false, true) }, want: ['[one two three]'] },
  'its words written over one after the other': { body: para('a one two z'), sel: at(0, 2, 0, 9), then: (b) => b.ed.replaceAll([{ pa: '0', a: 2, b: 5 }, { pa: '0', a: 6, b: 9 }], 'x'), want: ['a [x x] z'] },
  'a change before it, suggested and rejected': { body: para('a TARGET z'), sel: at(0, 2, 0, 8), then: (b) => { b.ed.tracking = true; opInsert(b.ed, at(0, 0), 'aa'); opInsert(b.ed, at(0, 4, 0, 5), 'X'); b.ed.review(false, true) }, want: ['a [TARGET] z'] },
}

/** the text comment `id` marks, a line for each paragraph */
const marked = (blocks: Block[], id: string): string =>
  blocks.flatMap((b) => (b.t === 'p' ? [runsText((b.runs as RRun[]).filter((r) => r.cm?.includes(id)))] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.map((c) => marked(c.blocks, id))) : [])).filter(Boolean).join('\n')

for (const [name, c] of WHO.flatMap((who) => Object.entries(cases).map(([name, c]) => [`by ${who}: ${name}`, { who, ...c }] as const)))
  test(`a link asked for, and meanwhile, ${name}`, async () => {
    const [a, b, all] = await two(c.who, await bareDocx(c.body))
    const gone: unknown[] = []
    a.ed.asked.onLinkGone = (h) => gone.push(h)
    a.ed.input.lastSel = c.sel
    const held = a.ed.holdLink()!
    await c.then(b)
    await settle(all)
    const before = said(a.st.blocks)
    expect(gone.length).toBe(c.want ? 0 : 1)
    await a.ed.setLink(c.url === undefined ? URL : c.url, null, held)
    await settle(all)
    expect(said(a.st.blocks)).toEqual(c.want ?? before)
    expect(said(b.st.blocks)).toEqual(said(a.st.blocks))
    expect(!!held.gone).toBe(!c.want)
    close(all)
  })

for (const [name, c] of WHO.flatMap((who) => Object.entries({ ...cases, ...edits }).flatMap(([name, c]) => (c.sel.a.o === c.sel.f.o && c.sel.a.pa === c.sel.f.pa ? [] : [[`by ${who}: ${name}`, { who, ...c }] as const]))))
  test(`a comment begun, and meanwhile, ${name}`, async () => {
    const [a, b, all] = await two(c.who, await bareDocx(c.body))
    let told = 0
    a.ed.asked.onDrafts = () => told++
    const range = a.ed.commentRange(c.sel)!
    a.ed.asked.keep([range])
    await c.then(b)
    await settle(all)
    const want = c.want?.flatMap((t) => [...t.matchAll(/\[([^\]]*)\]/g)].map((m) => m[1])).join('\n') ?? null
    expect(range.gone ? null : range.said).toBe(want)
    if (want) expect(range.quote).toBe(want.replaceAll('\n', ' '))
    if (c.who === 'another') expect(told).toBeGreaterThan(0)
    expect(a.ed.markComment('0A0A0A0A', range)).toBe(!!want)
    await settle(all)
    for (const x of all) expect(marked(x.st.blocks, '0A0A0A0A')).toBe(want ?? '')
    close(all)
  })

test.each(WHO.slice(1))('held text is where it was after an undo of %s', async (who) => {
  const [a, , all] = await two(who, await bareDocx(para('abcdefghij') + para('klmno') + para('end')))
  const range = a.ed.commentRange(at(0, 2, 0, 6))!
  const over = a.ed.commentRange(at(0, 8, 1, 2))!
  a.ed.asked.keep([range, over])
  const both = () => [range, over].map((h) => h.said)
  const steps: [() => unknown, string[]][] = [
    [() => a.ed.replaceAll([{ pa: '0', a: 1, b: 3 }, { pa: '0', a: 5, b: 7 }], 'REPL'), ['deREPL', 'ij\nkl']],
    [() => opDelete(a.ed, at(0, 13, 1, 1)), ['deREPL', 'il']],
    [() => opEnter(a.ed, at(0, 6)), ['d\neREPL', 'il']],
  ]
  const was = [['cdef', 'ij\nkl'], ...steps.map(([, now]) => now)]
  for (const [step, now] of steps) {
    step()
    await settle(all)
    expect(both()).toEqual(now)
  }
  for (const now of was.slice(0, -1).reverse()) {
    a.ed.undo()
    await settle(all)
    expect(both()).toEqual(now)
  }
  for (const now of was.slice(1)) {
    a.ed.redo()
    await settle(all)
    expect(both()).toEqual(now)
  }
  close(all)
})

test.each([...WHO])('held text through random edits of %s', async (who) => {
  const seeds = Number(process.env.HELD_SEEDS ?? 60)
  for (let seed = 1; seed <= seeds; seed++) {
    const rng = new Rng(seed * 131 + 9)
    // (each letter once: the text tells where each went)
    let next = 0x4e00
    const fresh = (n: number) => String.fromCharCode(...Array.from({ length: n }, () => next++))
    let lines = Array.from({ length: 1 + rng.int(3) }, () => fresh(2 + rng.int(6)))
    const all = lines.join('\n')
    let [x, y] = [rng.int(all.length), rng.int(all.length)].sort((p, q) => p - q)
    y++
    const text = all.slice(x, y)
    /** (a paragraph at an end that nothing of is selected is not of it) */
    const tight = () => {
      const s = lines.join('\n')
      while (x < y && s[x] === '\n') x++
      while (x < y && s[y - 1] === '\n') y--
    }
    if (!text.replaceAll('\n', '')) continue
    const [a, b, copies] = await two(who, await bareDocx(lines.map((l) => para(l)).join('') + para('end')))
    let gone = 0
    a.ed.asked.onLinkGone = () => gone++
    const place = (o: number) => { let pa = 0; while (o > lines[pa].length) o -= lines[pa++].length + 1; return { pa: String(pa), o } }
    const sel = { a: place(x), f: place(y) }
    a.ed.input.lastSel = sel
    const held = a.ed.holdLink()!
    const range = a.ed.commentRange(sel)!
    a.ed.asked.keep([range])
    tight()
    const log: string[] = []
    /** the text from `from` to `to` replaced by `put`: where what is held is after it (nothing: it was all replaced) */
    const edit = (from: number, to: number, put: string) => {
      const s = lines.join('\n')
      const whole = to > from && from <= x && to >= y
      // (what is put in at its edges, or for text that goes beyond them, is not of it)
      const start = to > from ? x - Math.max(0, Math.min(to, x) - from) + (from < x ? put.length : 0) : x + (from <= x ? put.length : 0)
      const end = to > from ? y - Math.max(0, Math.min(to, y) - from) + (from < y ? put.length : 0) : y + (from < y ? put.length : 0)
      ;[x, y] = [start, whole ? start : end]
      lines = (s.slice(0, from) + put + s.slice(to)).split('\n')
      return s.slice(from, to)
    }
    type Step = { cuts: [at: number, was: string, put: string][]; before: number[]; after: number[] }
    const [undos, redos]: Step[][] = [[], []]
    /** a step made: each of its changes, the last in the text first */
    const make = (changes: [from: number, to: number, put: string][]) => {
      const before = [x, y]
      const cuts = changes.map(([from, to, put]): Step['cuts'][number] => [from, edit(from, to, put), put])
      if (y > x) tight()
      undos.push({ cuts, before, after: [x, y] })
      // (what is typed next is a step of its own)
      for (const e of stepsOf(b)) e.t = 0
      redos.length = 0
    }
    /** a step taken back, or made again: for the one who made it, what is held is where it was */
    const replay = (from: Step[], to: Step[]) => {
      const step = from.pop()!
      const back = from === undos
      for (const [at, was, put] of back ? [...step.cuts].reverse() : step.cuts) edit(at, at + (back ? put : was).length, back ? was : put)
      if (who !== 'another') [x, y] = back ? step.before : step.after
      else if (y > x) tight()
      to.push(step)
    }
    for (let step = 0; step < 6 && y > x; step++) {
      const s = lines.join('\n')
      const kind = rng.next()
      if (kind < 0.25 && undos.length) {
        log.push('undo')
        b.ed.undo()
        replay(undos, redos)
        await settle(copies)
        continue
      }
      if (kind < 0.35 && redos.length) {
        log.push('redo')
        b.ed.redo()
        replay(redos, undos)
        await settle(copies)
        continue
      }
      if (kind < 0.5) {
        // (words here and there, all replaced at once)
        const put = fresh(1 + rng.int(3))
        const some: [number, number][] = []
        for (let i = rng.int(3); i < s.length; i += 1 + rng.int(6)) {
          const n = Math.min(1 + rng.int(3), s.slice(i).split('\n')[0].length)
          if (n) some.push([i, (i += n)])
        }
        log.push(`all ${JSON.stringify(some)} ${put}`)
        if (!some.length) continue
        b.ed.replaceAll(some.map(([from, to]) => { const p = place(from); return { pa: p.pa, a: p.o, b: p.o + to - from } }), put)
        make(some.reverse().map(([from, to]) => [from, to, put]))
        await settle(copies)
        continue
      }
      const from = rng.int(s.length + 1)
      const to = rng.chance(0.5) ? from : Math.min(s.length, from + rng.int(5))
      // (over the text up to the start of the next paragraph the mark between them stays, as in Word)
      const over = to > from && s[to - 1] !== '\n' && rng.chance(0.4)
      const put = to > from ? (over ? fresh(1 + rng.int(3)) : '') : rng.chance(0.25) ? '\n' : fresh(1 + rng.int(3))
      log.push(`${from}-${to} ${JSON.stringify(put)}`)
      const at = { a: place(from), f: place(to) }
      if (put === '\n') opEnter(b.ed, at)
      else if (put) opInsert(b.ed, at, put)
      else opDelete(b.ed, at)
      make([[from, to, put]])
      await settle(copies)
    }
    const why = `seed ${seed}: ${JSON.stringify(text)} ${JSON.stringify(lines)} ${log.join('; ')}`
    expect(gone > 0, why).toBe(y <= x)
    expect(range.gone ? null : range.said, why).toBe(y > x ? lines.join('\n').slice(x, y) : null)
    if (y > x) {
      await a.ed.setLink(URL, null, held)
      await settle(copies)
      const linked = said(a.st.blocks).join('').match(/\[[^\]]*\]/g)?.map((t) => t.slice(1, -1)).join('') ?? ''
      expect(linked, why).toBe(lines.join('\n').slice(x, y).replaceAll('\n', ''))
      expect(said(b.st.blocks), why).toEqual(said(a.st.blocks))
    }
    close(copies)
  }
}, 60_000)

test.each([...WHO])('held text through suggestions of %s, accepted or rejected', async (who) => {
  const seeds = Number(process.env.HELD_SEEDS ?? 60)
  for (let seed = 1; seed <= seeds; seed++) {
    const rng = new Rng(seed * 137 + 5)
    let next = 0x4e00
    const fresh = (n: number) => String.fromCharCode(...Array.from({ length: n }, () => next++))
    const n = 4 + rng.int(8)
    const [a, b, copies] = await two(who, await bareDocx(para(fresh(n)) + para('end')))
    const runs = () => (b.st.blocks[0] as { runs: RRun[] }).runs
    const steps = () => stepsOf(b)
    let [x, y] = [rng.int(n), rng.int(n)].sort((p, q) => p - q)
    y++
    const range = a.ed.commentRange(at(0, x, 0, y))!
    a.ed.asked.keep([range])
    b.ed.tracking = true
    const log = [`${runsText(runs())} ${x}-${y}`]
    const was: number[][] = []
    for (let step = 0; step < 7 && y > x; step++) {
      const old = runsText(runs())
      const kind = rng.next()
      const back = kind < 0.2 && was.length > 0
      const [before, made] = [[x, y], steps().length]
      if (back) (log.push('undo'), b.ed.undo())
      else if (kind < 0.3 && step > 1) {
        const accept = rng.chance(0.5)
        log.push(accept ? 'accept' : 'reject')
        b.ed.review(accept, true)
      } else {
        const from = rng.int(old.length + 1)
        let to = rng.chance(0.4) ? from : Math.min(old.length, from + 1 + rng.int(4))
        // (own suggestions go, other text is struck out: a range of one or the other)
        const mine = [...runs()].flatMap((r) => Array.from(runsText([r]), () => (r as { tc?: { k: string } }).tc?.k === 'ins'))
        while (to > from && mine.slice(from, to).some((m) => m !== mine[from])) to--
        const put = to > from && rng.chance(0.5) ? '' : fresh(1 + rng.int(2))
        log.push(`${from}-${to} ${JSON.stringify(put)}`)
        if (put) opInsert(b.ed, at(0, from, 0, to), put)
        else opDelete(b.ed, at(0, from, 0, to))
      }
      for (const e of steps()) e.t = 0
      const now = runsText(runs())
      await settle(copies)
      // each letter is there once: what stayed of the old text tells what was put in where
      const [stay, had] = [new Set(now), new Set(old)]
      let [i, j, s, e] = [0, 0, x, y]
      let left = 0
      while (i < old.length || j < now.length) {
        if (i < old.length && old[i] === now[j]) {
          if (i >= x && i < y) left++
          ;(i++, j++)
          continue
        }
        const [at0, to0] = [i, j]
        while (i < old.length && !stay.has(old[i])) i++
        while (j < now.length && !had.has(now[j])) j++
        const [del, ins] = [i - at0, j - to0]
        if (!del && !ins) throw new Error('moved')
        if (x > at0 || (x === at0 && !del)) s = Math.max(x, i) + j - i
        if (y > at0) e = Math.max(y, i) + j - i
      }
      if (who !== 'another' && back) [x, y] = was.pop()!
      else {
        if (back) was.pop()
        else if (steps().length > made) was.push(before)
        ;[x, y] = left ? [s, e] : [x, x]
      }
    }
    const why = `seed ${seed}: ${log.join('; ')} → ${runsText(runs())}`
    expect(range.gone ? null : range.said, why).toBe(y > x ? runsText(runs()).slice(x, y) : null)
    close(copies)
  }
}, 60_000)

test.each([...WHO])('held text over tables and page breaks through random edits of %s', async (who) => {
  const seeds = Number(process.env.HELD_SEEDS ?? 60)
  for (let seed = 1; seed <= seeds; seed++) {
    const rng = new Rng(seed * 139 + 3)
    let next = 0x4e00
    const fresh = (n: number) => String.fromCharCode(...Array.from({ length: n }, () => next++))
    const some = () => {
      const kind = rng.next()
      if (kind < 0.3) return table(Array.from({ length: 1 + rng.int(2) }, () => [fresh(3), fresh(3)]))
      if (kind < 0.5) return `<w:p><w:r><w:t>${fresh(3)}</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>${fresh(3)}</w:t></w:r></w:p>`
      return para(fresh(1 + rng.int(6)))
    }
    const [a, b, copies] = await two(who, await bareDocx(para(fresh(4)) + Array.from({ length: 1 + rng.int(4) }, some).join('') + para(fresh(5))))
    /** every place there is, in order */
    const places = (c: Copy, blocks: Block[] = c.st.blocks, up = ''): [pa: string, n: number][] =>
      blocks.flatMap((x, i): [string, number][] => (x.t === 'p' ? [[`${up}${i}`, runsText(x.runs as RRun[]).length]] : x.t === 'tbl' ? x.rows.flatMap((r, ri) => r.cells.flatMap((c1, ci) => places(c, c1.blocks, `${up}${i}.${ri}.${ci}.`))) : []))
    const text = (c: Copy, blocks: Block[] = c.st.blocks): string => blocks.map((x) => (x.t === 'p' ? runsText(x.runs as RRun[]) : x.t === 'tbl' ? x.rows.map((r) => r.cells.map((y) => text(c, y.blocks)).join('')).join('') : '')).join('')
    const pick = (c: Copy, wide: boolean): Sel => {
      const all = places(c)
      const i = rng.int(all.length)
      const j = wide ? Math.min(all.length - 1, i + rng.int(3)) : i
      const [x, y] = [rng.int(all[i][1] + 1), rng.int(all[j][1] + 1)]
      return i === j && x > y ? { a: { pa: all[i][0], o: y }, f: { pa: all[i][0], o: x } } : { a: { pa: all[i][0], o: x }, f: { pa: all[j][0], o: y } }
    }
    const sel = pick(a, true)
    a.ed.input.lastSel = sel
    const range = a.ed.asked.range(sel) as unknown as ReturnType<typeof a.ed.commentRange>
    if (!range?.said.replaceAll('\n', '')) {
      close(copies)
      continue
    }
    a.ed.asked.keep([range])
    const letters = (t: string) => new Set(t.replaceAll('\n', '').replaceAll('\uFFFC', ''))
    const before = text(b)
    /** what was held at any time, and what was not */
    const held = letters(range.said)
    const never = new Set([...letters(before)].filter((x) => !held.has(x)))
    const log = [`${JSON.stringify(sel)} ${JSON.stringify(range.said)}`]
    /** what was held with so many steps for Undo (a command may make two) */
    const states = new Map([[stepsOf(b).length, range.said]])
    for (let step = 0; step < 4 && !range.gone; step++) {
      const was = range.said
      const kind = rng.next()
      const undone = kind < 0.25 && stepsOf(b).length > 0
      if (!undone) for (const n of states.keys()) if (n > stepsOf(b).length) states.delete(n)
      if (undone) (log.push('undo'), b.ed.undo())
      else {
        const at = pick(b, kind < 0.75)
        b.ed.input.lastSel = at
        const one = at.a.pa === at.f.pa && at.a.o === at.f.o
        const put = one || kind < 0.4 ? fresh(2) : ''
        const op = kind < 0.8 ? 'text' : at.a.pa.includes('.') ? rng.pick(['rowAbove', 'rowBelow', 'delRow', 'delCol', 'colLeft'] as const) : 'table'
        log.push(`${op} ${JSON.stringify(at)} ${put}`)
        if (op === 'text') put ? opInsert(b.ed, at, put) : opDelete(b.ed, at)
        else if (op === 'table') b.ed.insertTable(1, 1)
        else b.ed.tableOp(op)
      }
      for (const e of stepsOf(b)) e.t = 0
      await settle(copies)
      const [now, why] = [letters(text(b)), `seed ${seed}: ${log.join('; ')} → ${JSON.stringify(said(a.st.blocks))}`]
      const stay = [...letters(was)].filter((x) => now.has(x))
      expect(!!range.gone, why).toBe(!stay.length)
      if (range.gone) break
      const has = letters(range.said)
      expect(stay.filter((x) => !has.has(x)), why).toEqual([])
      // (another's undo is a change like any other here: an end that was written over goes to the end of what comes back)
      if (undone && who === 'another') for (const x of has) never.delete(x)
      expect([...has].filter((x) => never.has(x)), why).toEqual([])
      const known = states.get(stepsOf(b).length)
      if (undone && who !== 'another' && known !== undefined) expect(range.said, why).toBe(known)
      states.set(stepsOf(b).length, range.said)
    }
    close(copies)
  }
}, 60_000)

test('all of a long document held: words replaced all through it are one look at it, not one each', async () => {
  const time = async (n: number) => {
    const [a, , all] = await two('the same one, alone', await bareDocx(Array.from({ length: n }, (_, i) => para(`word ${i}`)).join('')))
    const range = a.ed.commentRange(at(0, 0, n - 1, 4))!
    a.ed.asked.keep([range])
    let best = Infinity
    for (const [i, put] of ['one', 'two', 'six'].entries()) {
      const t = performance.now()
      a.ed.replaceAll(Array.from({ length: n - 2 }, (_, k) => ({ pa: String(k + 1), a: 0, b: i ? 3 : 4 })), put)
      best = Math.min(best, performance.now() - t)
    }
    expect(range.said).toStartWith('word 0\nsix 1\nsix 2')
    close(all)
    return best
  }
  await time(500)
  // (one each: 16 times as long for four times the paragraphs)
  expect((await time(4000)) / (await time(1000))).toBeLessThan(10)
}, 60_000)

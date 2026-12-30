/** Two people give one text, or one paragraph, two formats at the same moment (#431) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, ParaDirty, Paragraph, RunSet, RunStyle } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import type { Splice } from '../src/collab/docx-text'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para } from './docx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function join(hub: CollabHub, name: string, src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  registerHost(client, 'docx', { editor: ed, st })
  const wire = { ms: 1 }
  return { client, st, ed, name, wire, collab: startCollab(client, { transport: new MemoryTransport(hub, () => wire.ms), room: 'd', user: { name } }) }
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

async function room(body: string, n: number, fn: (cs: Copy[], hub: CollabHub) => Promise<void>) {
  const hub = new CollabHub()
  const src = await bareDocx(body)
  const cs: Copy[] = []
  for (let i = 0; i < n; i++) cs.push(await join(hub, 'ABC'[i], src))
  try {
    await settle(cs)
    await fn(cs, hub)
  } finally {
    for (const c of cs) {
      c.collab.close()
      c.client.destroy()
    }
  }
}

/** the paragraphs of the saved file: their properties, and each run with its own */
async function saved(c: Copy): Promise<string[]> {
  const xml = new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(await c.client.call('save')))).bytes('word/document.xml'))
  return [...xml.matchAll(/<w:p>(.*?)<\/w:p>/g)].map(([, p]) =>
    [
      [...(/<w:pPr>(.*?)<\/w:pPr>/.exec(p)?.[1] ?? '').matchAll(/<w:(pStyle|jc|numId|spacing|ind)\b([^>]*)\/>/g)].map(([, k, v]) => (k === 'numId' ? 'list' : `${k}${v.replace(/w:\w+=|"/g, '')}`)).join(','),
      ...[...p.replace(/<w:pPr>.*?<\/w:pPr>/, '').matchAll(/<w:r>(?:<w:rPr>(.*?)<\/w:rPr>)?<w:t[^>]*>(.*?)<\/w:t><\/w:r>/g)].map(([, look = '', text]) => {
        const set = [...look.matchAll(/<w:(b|i|u|color|sz|strike)\b(?: w:val="([^"]*)")?\/>/g)].map(([, k, v]) => k + (v ?? ''))
        return set.length ? `${text}{${set.join(' ')}}` : text
      }),
    ].join('|'),
  )
}

type Step = (c: Copy) => void
const at = (p: number, o: number, q = p, e = o): Sel => ({ a: { pa: String(p), o }, f: { pa: String(q), o: e } })
const on = (sel: Sel, s: Partial<RunStyle>, d: RunSet): Step => (c) => {
  c.ed.input.sel = () => sel
  c.ed.format(s, d)
}
const QUICK = at(0, 4, 0, 9)
const bold = (sel = QUICK) => on(sel, { b: true }, { b: true })
const italic = (sel = QUICK) => on(sel, { i: true }, { i: true })
const red = (sel = QUICK) => on(sel, { color: '#FF0000' }, { color: 'FF0000' })
const big = (sel = QUICK) => on(sel, { sz: 20 }, { sz: 20 })
const para1 = (d: ParaDirty, ps = {}, sel = at(0, 0, 0, 1)): Step => (c) => {
  c.ed.input.sel = () => sel
  c.ed.setPara(d, ps, sel)
}
const heading = (sel?: Sel) => para1({ style: 'Heading1' }, {}, sel)
const list = (sel?: Sel) => para1({ list: 'bullet' }, {}, sel)
const center = (sel?: Sel) => para1({ align: 'center' }, { align: 'center' }, sel)

const DOC = para('The quick brown fox') + para('jumps over')

/** both orders at the hub: the two copies and their files have `want` (a function: by who was first) */
function both(name: string, a: Step, b: Step, want: string[] | ((first: number) => string[]), doc = DOC) {
  test(name, async () => {
    for (const first of [0, 1])
      await room(doc, 2, async (cs) => {
        cs[1 - first].wire.ms = 15
        a(cs[0])
        b(cs[1])
        await settle(cs)
        for (const c of cs) expect([first, ...(await saved(c))]).toEqual([first, ...(typeof want === 'function' ? want(first) : want)])
        const digests = await Promise.all(cs.map((c) => c.client.direct('collab.digest')))
        expect(digests[0]).toBe(digests[1])
      })
  })
}

describe('collab docx: two formats at the same moment (#431)', () => {
  const REST = '|jumps over'
  both('bold and italic', bold(), italic(), ['|The |quick{b i}| brown fox', REST])
  both('bold and a colour', bold(), red(), ['|The |quick{b colorFF0000}| brown fox', REST])
  both('bold and a size', bold(), big(), ['|The |quick{b sz40}| brown fox', REST])
  both('a colour and a size', red(), big(), ['|The |quick{colorFF0000 sz40}| brown fox', REST])
  both('on parts that overlap', bold(), italic(at(0, 7, 0, 15)), ['|The |qui{b}|ck{b i}| brown{i}| fox', REST])
  both('one inside the other', bold(at(0, 0, 0, 19)), italic(), ['|The {b}|quick{b i}| brown fox{b}', REST])
  both('over two paragraphs, and in one', bold(at(0, 4, 1, 5)), italic(), ['|The |quick{b i}| brown fox{b}', '|jumps{b}| over'])
  both('both over two paragraphs', bold(at(0, 4, 1, 5)), italic(at(0, 10, 1, 10)), ['|The |quick {b}|brown fox{b i}', '|jumps{b i}| over{i}'])
  both('two colours: the later one', red(), on(QUICK, { color: '#0000FF' }, { color: '0000FF' }), (first) => [`|The |quick{color${first ? 'FF0000' : '0000FF'}}| brown fox`, REST])
  both('bold with a colour, and italic with another', (c) => (bold()(c), red()(c)), (c) => (italic()(c), on(QUICK, { color: '#0000FF' }, { color: '0000FF' })(c)), (first) => [`|The |quick{b i color${first ? 'FF0000' : '0000FF'}}| brown fox`, REST])
  both('bold taken off, and italic', on(QUICK, { b: false }, { b: false }), italic(), ['|The |quick{b0 i}| brown fox', REST], `<w:p><w:r><w:t xml:space="preserve">The </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>quick</w:t></w:r><w:r><w:t xml:space="preserve"> brown fox</w:t></w:r></w:p>${para('jumps over')}`)
  both('bold, and Enter and italic in it', bold(), (c) => (opEnter(c.ed, at(0, 6)), italic(at(1, 0, 1, 3))(c)), ['|The |qu{b}', '|ick{b i}| brown fox', REST])
  both('bold, and a word typed in it and made italic', bold(), (c) => (opInsert(c.ed, at(0, 6), 'XY'), italic(at(0, 5, 0, 9))(c)), ['|The |q{b}|u{b i}|XY{i}|i{b i}|ck{b}| brown fox', REST])
  both('bold, and a deletion in it and italic', bold(), (c) => (opDelete(c.ed, at(0, 5, 0, 7)), italic(at(0, 4, 0, 7))(c)), ['|The |qck{b i}| brown fox', REST])

  both('a heading and centred', heading(), center(), ['pStyle Heading1,jc center|The quick brown fox', REST])
  both('a list and centred', list(), center(), ['list,jc center|The quick brown fox', REST])
  both('a heading and a list', heading(), list(), ['pStyle Heading1,list|The quick brown fox', REST])
  both('two paragraphs a heading, one of them centred', heading(at(0, 0, 1, 2)), center(), ['pStyle Heading1,jc center|The quick brown fox', 'pStyle Heading1|jumps over'])
  both('a heading, and bold', heading(), bold(), ['pStyle Heading1|The |quick{b}| brown fox', REST])
  both('a heading, and Enter with the second half centred', heading(), (c) => (opEnter(c.ed, at(0, 9)), center(at(1, 0, 1, 1))(c)), ['pStyle Heading1|The quick', 'pStyle Heading1,jc center| brown fox', REST])

  describe('a link made in the room', () => {
    const [OLD, NEW] = ['https://old.example/', 'https://new.example/']
    const link = (url: string | null, sel: Sel) => (c: Copy) => c.ed.setLink(url, sel)
    /** the text of the saved file with the address of each link, and whether it is bold */
    async function links(c: Copy): Promise<string[]> {
      const zip = await ZipArchive.open(new BlobSource(await c.client.call('save')))
      const [xml, rels] = await Promise.all(['word/document.xml', 'word/_rels/document.xml.rels'].map(async (p) => new TextDecoder().decode(await zip.bytes(p))))
      const to = new Map([...rels.matchAll(/<Relationship [^>]*>/g)].map(([r]) => [/ Id="([^"]*)"/.exec(r)![1], / Target="([^"]*)"/.exec(r)![1]]))
      return [...xml.matchAll(/<w:hyperlink r:id="([^"]*)"[^>]*>(.*?)<\/w:hyperlink>|<w:r>.*?<\/w:r>/g)].flatMap(([all, id, inner]) =>
        [...(inner ?? all).matchAll(/<w:r>(.*?)<w:t[^>]*>(.*?)<\/w:t><\/w:r>/g)].map(([, look, t]) => `${t}${/<w:b\/>/.test(look) ? '{b}' : ''}${id ? ` ${to.get(id)}` : ''}`))
    }
    const DOC = para('abcdefghi') + para('end')
    /** in both orders: the file of each, `want` (of who was first), and what is on screen says the same of the links */
    const linked = (name: string, before: ((c: Copy) => Promise<void>) | undefined, a: (c: Copy) => unknown, b: (c: Copy) => unknown, want: string[] | ((first: number) => string[])) =>
      test(name, async () => {
        for (const first of [0, 1])
          await room(DOC, 2, async (cs) => {
            await before?.(cs[0])
            await settle(cs)
            cs[1 - first].wire.ms = 15
            await Promise.all([a(cs[0]), b(cs[1])])
            await settle(cs)
            for (const c of cs) {
              const file = await links(c)
              expect([first, ...file]).toEqual([first, ...(typeof want === 'function' ? want(first) : want), 'end'])
              const seen = (c.st.blocks[0] as Paragraph).runs.map((r) => `${runsText([r] as RRun[])}${(r as { s?: RunStyle }).s?.b ? '{b}' : ''}${(r as { href?: string }).href ? ` ${(r as { href?: string }).href}` : ''}`)
              expect(seen).toEqual(file.slice(0, -1))
            }
            const digests = await Promise.all(cs.map((c) => c.client.direct('collab.digest')))
            expect(digests[0]).toBe(digests[1])
          })
      })
    linked('given a new address, and made bold', link(OLD, at(0, 0, 0, 6)), link(NEW, at(0, 0, 0, 6)), bold(at(0, 0, 0, 6)), [`abcdef{b} ${NEW}`, 'ghi'])
    linked('taken off, and a part of it made bold with the text after it', link(OLD, at(0, 0, 0, 6)), link(null, at(0, 0, 0, 6)), bold(at(0, 3, 0, 9)), ['abc', 'defghi{b}'])
    linked('two addresses for one text: the later one', undefined, link(OLD, at(0, 0, 0, 6)), link(NEW, at(0, 0, 0, 6)), (first) => [`abcdef ${first ? OLD : NEW}`, 'ghi'])
    linked('made of a text that is made bold', undefined, link(NEW, at(0, 0, 0, 6)), bold(at(0, 0, 0, 6)), [`abcdef{b} ${NEW}`, 'ghi'])
  })

  test('three people', async () => {
    for (const order of [[0, 1, 2], [2, 0, 1], [1, 2, 0]])
      await room(DOC, 3, async (cs) => {
        order.forEach((who, k) => (cs[who].wire.ms = 1 + k * 12))
        bold(at(0, 0, 0, 9))(cs[0])
        italic(at(0, 4, 1, 5))(cs[1])
        red(at(0, 7, 0, 15))(cs[2])
        center()(cs[0])
        list(at(0, 0, 1, 1))(cs[2])
        await settle(cs)
        for (const c of cs) expect(await saved(c)).toEqual(['list,jc center|The {b}|qui{b i}|ck{b i colorFF0000}| brown{i colorFF0000}| fox{i}', 'list|jumps{i}| over'])
      })
  })

  test('an editor too old to say what it changed: its format is the only one, when it is the later one', async () => {
    const { across } = await import('../src/collab/docx-text')
    const run = (d: RunSet) => [{ t: 'text' as const, text: 'abc', s: { sz: 11, ...(d as object) }, d }]
    const old: Splice = { at: 0, del: 3, ins: run({ b: true }), look: true }
    const now: Splice = { at: 0, del: 3, ins: run({ i: true }), look: true, given: ['d.i', 's.i'] }
    expect(across(old, now)[0].ins).toEqual(old.ins)
    expect(across(now, old)[0].ins).toEqual(run({ b: true, i: true }).map((r) => ({ ...r, s: { sz: 11, b: true, i: true } })) as never)
    for (const bad of [['__proto__.x'], 'd.b', [1], Array(500).fill('d.b')]) expect(across({ ...now, given: bad as never }, old)[0].ins).toEqual(now.ins)
  })

  test('random: of every attribute, on every character, the value sequenced last', async () => {
    const TEXTS = ['abcdefgh', 'ijklmn', 'opqrstuv']
    for (let seed = 1; seed <= Number(process.env.FORMAT_SEEDS ?? 25); seed++) {
      let x = seed * 7919
      const rand = (n: number) => (x = (x * 48271) % 2147483647) % n
      await room(TEXTS.map((t) => para(t)).join(''), 3, async (cs, hub) => {
        const made: { kind: number; k: number; p: number; o: number; q: number; e: number; mark: string }[] = []
        for (let k = 0; k < 10; k++) {
          const c = cs[rand(3)]
          c.wire.ms = rand(12)
          let [p, q] = [rand(3), rand(3)]
          if (p > q) [p, q] = [q, p]
          const o = rand(TEXTS[p].length)
          const e = p === q ? o + 1 + rand(TEXTS[q].length - o) : 1 + rand(TEXTS[q].length)
          const kind = rand(5)
          const color = `0000${(16 + k).toString(16).toUpperCase()}`
          const sel = at(p, o, q, e)
          const mark = [`"color":"${color}"`, `"sz":${30 + k}`, `"font":"F${k}"`, `"indL":${300 + k}`, `"after":${400 + k}`][kind]
          if (kind === 0) on(sel, { color: `#${color}` }, { color })(c)
          else if (kind === 1) on(sel, { sz: 30 + k }, { sz: 30 + k })(c)
          else if (kind === 2) on(sel, { font: `F${k}` }, { font: `F${k}` })(c)
          else para1(kind === 3 ? { indL: 300 + k } : { after: 400 + k }, kind === 3 ? { indL: 300 + k } : { after: 400 + k }, sel)(c)
          made.push({ kind, k, p, o, q, e, mark })
          if (rand(3) === 0) await sleep(rand(10))
        }
        await settle(cs)
        const log = hub.rooms.get('d')!.log.flatMap((b) => b.ops.map((op) => JSON.stringify(op)))
        const when = (m: (typeof made)[number]) => log.findIndex((op) => op.includes(m.mark))
        made.sort((a, b) => when(a) - when(b))
        const want = TEXTS.map((t, i) => {
          const of = (kind: number, o?: number) => made.filter((m) => m.kind === kind && i >= m.p && i <= m.q && (o === undefined || ((i > m.p || o >= m.o) && (i < m.q || o < m.e)))).at(-1)?.k
          return [of(3), of(4), ...[...t].map((ch, o) => [ch, of(0, o), of(1, o), of(2, o)].map((v) => v ?? '-').join(' '))]
        })
        const has = (c: Copy) =>
          c.st.blocks.map((b: Block) => {
            const p = b as Paragraph
            const n = (v: unknown, less: number) => (typeof v === 'number' ? v - less : undefined)
            return [n(p.pd?.indL, 300), n(p.pd?.after, 400), ...p.runs.flatMap((r) => { const d = (r as { d?: RunSet }).d; return [...runsText([r] as RRun[])].map((ch) => [ch, d?.color ? parseInt(d.color, 16) - 16 : '-', n(d?.sz, 30) ?? '-', d?.font?.slice(1) ?? '-'].join(' ')) })]
          })
        for (const c of cs) expect([seed, ...has(c)]).toEqual([seed, ...want])
        expect(new Set(await Promise.all(cs.map((c) => c.client.direct('collab.digest')))).size).toBe(1)
      })
    }
  }, 120_000)
})

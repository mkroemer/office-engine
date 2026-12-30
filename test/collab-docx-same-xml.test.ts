/**
 * Copies of a room save the same document.xml, whatever each of them has read back of what it wrote: two copies edit a
 * document of tracked fields, tracked page breaks, links around objects and content controls (typing, Enter, Backspace,
 * reviews, undo and redo), a third joins late; after every round the three are compared.
 *
 *   SAME_SEEDS=300 SAME_FROM=1 bun test test/collab-docx-same-xml.test.ts   more seeds
 */
import { describe, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { registerHost } from '../src/collab/hosts'
import { MemoryTransport } from '../src/collab/transport'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { plen, type RRun, type Sel } from '../src/react/edit/rich'
import type { Block } from '../src/core/docx/types'
import { bareDocx } from './docx-builder'
import { problems } from './docx-valid'

const t = (s: string, name = 't') => `<w:r><w:${name} xml:space="preserve">${s}</w:${name}></w:r>`
const by = (tag: string, id: number, inner: string) => `<w:${tag} w:id="${id}" w:author="B" w:date="2020-01-01T00:00:00Z">${inner}</w:${tag}>`
const fc = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
const page = (gone = false) => {
  const i = gone ? 'delInstrText' : 'instrText'
  return `${fc('begin')}<w:r><w:${i} xml:space="preserve"> PAGE </w:${i}></w:r>${fc('separate')}${t('5', gone ? 'delText' : 't')}${fc('end')}`
}
const br = '<w:r><w:br w:type="page"/></w:r>'
const note = '<w:r><w:footnoteReference w:id="1"/></w:r>'
const BODIES = [
  `<w:p>${t('ak')}${by('ins', 100, t('bk') + page() + t('cp'))}</w:p>`,
  `<w:p>${t('ak')}${by('del', 100, t('bk', 'delText') + page(true) + t('cp', 'delText'))}${t('dq')}</w:p>`,
  `<w:p>${t('ab')}${fc('begin')}<w:r><w:instrText> PAGE </w:instrText></w:r>${fc('separate')}${by('del', 101, t('3', 'delText'))}${by('ins', 102, t('4'))}${fc('end')}${t('cd')}</w:p>`,
  `<w:p>${t('one')}${by('del', 103, br)}${t('two')}${by('ins', 104, br + t('three'))}</w:p>`,
  `<w:p><w:hyperlink w:anchor="top">${t('li')}${note}${br}<w:fldSimple w:instr=" PAGE ">${t('7')}</w:fldSimple>${t('nk')}</w:hyperlink>${t('end')}</w:p>`,
  `<w:p>${by('ins', 105, `<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>${t('in')}${note}${page()}<w:hyperlink w:anchor="a">${t('go')}</w:hyperlink>${t('out')}</w:sdtContent></w:sdt>`)}</w:p>`,
]

const instr = (code: string) => `<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>`
const field = (code: string, result: string) => fc('begin') + instr(code) + fc('separate') + result + fc('end')
const [BEGIN, SEP, END] = ['begin', 'separate', 'end'].map((type) => `<w:fldChar w:fldCharType="${type}"/>`)
/** fields whose marks and instructions take no room: what is deleted around them and across them */
const FIELD_BODIES = [
  `<w:p>${t('ak')}${field('DATE', t('2024'))}${t('cp')}</w:p>`,
  `<w:p>${field('HYPERLINK "https://a.example/x"', t('page') + t('s'))}${t(' on ')}${field('MERGEFIELD Name', t('Ann'))}</w:p>`,
  `<w:p>${t('if ')}${fc('begin')}${instr('IF ')}${field('PAGE', t('1'))}${instr(' = 1 "yes"')}${fc('separate')}${t('yes')}${fc('end')}${t(' end')}</w:p>`,
  `<w:p>${t('a')}${fc('begin')}${instr('IF 2=2')}${fc('separate')}${t('one')}</w:p><w:p>${t('two')}${fc('end')}${t('b')}</w:p>`,
  `<w:p>${field('DATE', t('x'))}${field('REF a', '')}${t('mid')}${field('DATE', t('y'))}</w:p>`,
  // (marks that share their run with text, with each other, with a tab and a break)
  `<w:p><w:r><w:t>ak</w:t>${BEGIN}</w:r>${instr('DATE')}<w:r>${SEP}<w:t>2024</w:t></w:r><w:r><w:t>ef</w:t>${END}<w:tab/><w:t>cp</w:t></w:r></w:p>`,
  `<w:p>${t('a ')}<w:r>${BEGIN}<w:instrText> REF x </w:instrText>${SEP}<w:t>one</w:t><w:br/><w:t>two</w:t>${END}</w:r>${t(' b ')}<w:r>${BEGIN}<w:instrText> DATE </w:instrText>${SEP}${END}</w:r></w:p>`,
  `<w:p><w:r><w:tab/>${BEGIN}<w:instrText> HYPERLINK "https://a.example/x" </w:instrText>${SEP}</w:r>${t('page')}<w:r>${END}${BEGIN}</w:r>${instr('DATE')}${fc('separate')}<w:r><w:t>y</w:t>${END}<w:t>z</w:t></w:r></w:p>`,
]

const GREY = '<w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr>'
const ask = (id: number, inner: string) => `<w:sdt><w:sdtPr><w:id w:val="${id}"/><w:showingPlcHdr/><w:text/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`
/** controls that show their prompt (#297): a paragraph, two, in a line, around a cell and in one, around a row with others in it */
const PROMPT_BODIES = [
  `<w:p>${t('ak')}</w:p>${ask(61, `<w:p><w:r>${GREY}<w:t>Name</w:t></w:r></w:p>`)}<w:p>${t('cp')}</w:p>`,
  ask(62, `<w:p><w:r>${GREY}<w:t>Name</w:t></w:r></w:p><w:p><w:r>${GREY}<w:t>town</w:t></w:r></w:p>`) + `<w:p>${t('cp')}</w:p>`,
  `<w:p>${t('ak')}${ask(63, `<w:r>${GREY}<w:t>Na</w:t><w:br w:type="page"/><w:t>me</w:t></w:r>`)}${t('dq')}</w:p><w:p>${ask(64, `<w:r>${GREY}<w:t>Name</w:t></w:r>`)}</w:p>`,
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${ask(65, `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r>${GREY}<w:t>Name</w:t></w:r></w:p></w:tc>`)}<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${ask(66, `<w:p><w:r>${GREY}<w:t>Town</w:t></w:r></w:p>`)}<w:p>${t('x')}</w:p></w:tc></w:tr></w:tbl><w:p>${t('cp')}</w:p>`,
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${ask(67, `<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${t('ak')}</w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${ask(68, `<w:p><w:r>${GREY}<w:t>Na</w:t></w:r>${ask(69, `<w:r>${GREY}<w:t>me</w:t></w:r>`)}</w:p>`)}<w:p>${t('x')}</w:p></w:tc></w:tr>`)}</w:tbl><w:p>${t('cp')}</w:p>`,
]

async function open(hub: CollabHub, name: string, src: Blob, rnd: (n: number) => number) {
  const client = await DocumentClient.open(src, { worker: false })
  // (the worker answers an edit when it can: an edit made meanwhile goes from the model the last one left)
  const direct = client.direct.bind(client) as (m: string, ...a: unknown[]) => Promise<unknown>
  client.direct = ((m: string, ...a: unknown[]) => direct(m, ...a).then(async (r) => (m === 'docx.edit' ? (await Bun.sleep(rnd(3)), r) : r))) as typeof client.direct
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  const done = new Promise<void>((r) => client.on('docx:done', () => r()))
  void client.call('docx.start')
  await done
  const ed = new DocxEditor(client, st, () => {})
  let at: Sel | null = null
  ed.input.sel = () => at
  ed.input.readSel = () => null
  registerHost(client, 'docx', { editor: ed, st })
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1 + rnd(4)), room: 'r', user: { name } })
  const select = (a: Sel) => (at = ed.input.lastSel = a)
  return { client, st, ed, collab, select }
}
type Copy = Awaited<ReturnType<typeof open>>

async function settle(cs: { collab: Collab; ed: DocxEditor }[]) {
  for (let i = 0; i < 400; i++) {
    await Bun.sleep(4)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

const xml = async (x: Copy) => (await ZipArchive.open(new BlobSource(await x.client.call('save')))).text('word/document.xml')

/** one thing a person does, at a place of the document as `x` has it */
function act(x: Copy, rnd: (n: number) => number, tables: boolean, fields = false): string {
  const all = places(x.st.blocks)
  if (!all.length) return 'none'
  const { pa: i, p } = all[rnd(all.length)]
  const len = plen(p.runs as RRun[])
  const o = rnd(len + 1)
  const caret = { a: { pa: i, o }, f: { pa: i, o } }
  const range = { a: { pa: i, o: 0 }, f: { pa: i, o: len } }
  // (a row put in or taken out, the caret in a cell)
  if (tables && i.includes('.') && !rnd(6)) {
    const kind = (['rowBelow', 'rowAbove', 'delRow'] as const)[rnd(3)]
    x.select(caret)
    x.ed.tableOp(kind)
    return `${kind}@${i}`
  }
  const kind = rnd(14)
  // (among fields: deleting forwards, and a part of the text deleted or typed over)
  if (fields && kind >= 10 && !rnd(2)) {
    const to = { pa: i, o: Math.min(len, o + 1 + rnd(6)) }
    const part = { a: caret.a, f: kind === 10 ? caret.a : to }
    x.select(part)
    if (kind === 10) opDeleteForward(x.ed, part)
    else if (kind === 11) opDelete(x.ed, part)
    else opInsert(x.ed, part, 'z')
    return `${['del', 'cut', 'over'][Math.min(2, kind - 10)]}@${i}.${o}-${part.f.o}`
  }
  x.select(kind === 7 || kind === 12 ? range : caret)
  if (kind === 0) opEnter(x.ed, caret)
  else if (kind === 1) opBackspace(x.ed, caret)
  else if (kind === 2) x.ed.undo()
  else if (kind === 3) x.ed.redo()
  else if (kind === 4) x.ed.review(!!rnd(2), true)
  else if (kind === 5) x.ed.gotoChange(rnd(2) ? 1 : -1)
  else if (kind === 6 || kind === 7) x.ed.review(!!rnd(2))
  else if (kind === 8) x.ed.insertPageBreak()
  else if (kind === 9) x.ed.setTracking(!x.ed.tracking)
  else if (kind === 12) x.ed.format({ b: true }, { b: true })
  else opInsert(x.ed, caret, 'q')
  return `${kind}@${i}.${o}`
}

const W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"'
const control = (id: number, pr: string, inner: string) => `<w:sdt><w:sdtPr><w:id w:val="${id}"/>${pr}</w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`
const cell = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${inner}</w:p></w:tc>`
const row = (id: number, a: string, b: string) => control(id, `<w15:repeatingSectionItem ${W15}/>`, `<w:tr>${cell(a)}${cell(b)}</w:tr>`)
/** a table of a repeating section whose cells hold tracked fields, controls and a tracked break */
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${control(
  50,
  `<w15:repeatingSection ${W15}/>`,
  row(51, t('ce') + by('ins', 110, t('bk') + page() + t('cp')), control(52, '', t('held') + note)) + row(53, control(54, '', page(false) + t('x')), by('del', 111, page(true)) + t('yz')),
)}</w:tbl>`

/** where the paragraphs of the document are: those of the table's cells too */
function places(blocks: readonly Block[]): { pa: string; p: Paragraph }[] {
  return blocks.flatMap((b, i) =>
    b.t === 'p' ? [{ pa: String(i), p: b }] : b.t === 'tbl' ? b.rows.flatMap((r, ri) => r.cells.flatMap((c, ci) => c.blocks.flatMap((x, k) => (x.t === 'p' ? [{ pa: `${i}.${ri}.${ci}.${k}`, p: x }] : [])))) : [],
  )
}

/** a field of `xml` without one of its marks */
function unpaired(xml: string): string | undefined {
  const open: boolean[] = []
  for (const [, type] of xml.matchAll(/w:fldCharType="(\w+)"/g)) {
    if (type === 'begin') open.push(false)
    else if (!open.length) return `a field ${type} mark without a begin`
    else if (type === 'separate') open[open.length - 1] = true
    else open.pop()
  }
  return open.length ? 'a field without its end mark' : undefined
}

/** what differs between the saved files of a room run from `seed` (undefined: nothing) */
async function run(seed: number, tables = false, fields = false, bodies?: string[]): Promise<string | undefined> {
  let s = seed * 7919 + 11
  const rnd = (n: number) => (s = (s * 48271) % 2147483647) % n
  const of = bodies ?? (fields ? FIELD_BODIES : BODIES)
  const paragraphs = of[seed % of.length] + (rnd(2) ? of[rnd(of.length)].replaceAll('w:id="', 'w:id="2') : '')
  const body = tables ? paragraphs + TABLE + `<w:p>${t('end')}</w:p>` : paragraphs
  const src = await bareDocx(body)
  const valid = !problems(body).length
  const hub = new CollabHub()
  const copies = [await open(hub, 'a', src, rnd), await open(hub, 'b', src, rnd)]
  await settle(copies)
  const log: string[] = []
  try {
    for (let round = 0; round < 6; round++) {
      // one edits and the other types, or both do anything
      for (let k = 0, n = 1 + rnd(3); k < n; k++) {
        const who = rnd(2)
        log.push(`${'ab'[who]}:${act(copies[who], rnd, tables, fields)}`)
        if (rnd(2)) await Bun.sleep(rnd(5))
      }
      await settle(copies)
      log.push('|')
      if (round === 2) {
        copies.push(await open(hub, 'c', src, rnd))
        await settle(copies)
      }
      const [first, ...rest] = await Promise.all(copies.map(xml))
      const broken = fields ? unpaired(first) : undefined
      if (broken) return `seed ${seed}: ${broken} after ${log.join(' ')}: ${first}`
      for (const [k, other] of rest.entries())
        if (other !== first) {
          let at = 0
          while (first[at] === other[at]) at++
          return `seed ${seed}: copy ${'bc'[k]} saves otherwise than a after ${log.join(' ')}\n  a: ${first.slice(at - 300, at + 300)}\n  ${'bc'[k]}: ${other.slice(at - 300, at + 300)}`
        }
      if (/<[^<>]*\s[\w:]+="(tc|sdt|dp):/.test(first)) return `seed ${seed}: a placeholder is saved after ${log.join(' ')}`
      if (valid && problems(first.slice(first.indexOf('<w:body>') + 8, first.lastIndexOf('<w:sectPr'))).some((p) => / id |outside a deletion|in a deletion/.test(p))) return `seed ${seed}: not valid after ${log.join(' ')}: ${first}`
    }
  } finally {
    for (const c of copies) c.collab.close()
    for (const c of copies) c.client.destroy()
  }
}

describe('collab docx: the same file from every copy', () => {
  const many = Number(process.env.SAME_SEEDS) || 0
  const from = Number(process.env.SAME_FROM) || 1
  const seeds = many ? Array.from({ length: many }, (_, i) => from + i) : [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 42, 72, 95]

  // the case found in review: typing on both sides of a tracked field, from one copy and then the other
  test('a page field in a tracked change with text after it, typed at from two copies', async () => {
    for (const body of BODIES.slice(0, 2)) {
      const src = await bareDocx(body)
      const hub = new CollabHub()
      const copies = [await open(hub, 'a', src, () => 0), await open(hub, 'b', src, () => 0)]
      await settle(copies)
      for (const [who, o] of [[1, 4], [0, 2]]) {
        const at = { a: { pa: '0', o }, f: { pa: '0', o } }
        copies[who].select(at)
        opInsert(copies[who].ed, at, 'Q')
        await settle(copies)
      }
      copies.push(await open(hub, 'c', src, () => 0))
      await settle(copies)
      const [a, b, c] = await Promise.all(copies.map(xml))
      expect(b).toBe(a)
      expect(c).toBe(a)
      for (const x of copies) x.collab.close()
      for (const x of copies) x.client.destroy()
    }
  })

  test('two copies agree when a control is typed over, a field link removed and text typed at a field, and after undo', async () => {
    const field = (code: string, result: string) => `${fc('begin')}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${fc('separate')}${result}${fc('end')}`
    const body = `<w:p>${t('a ')}<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${t('form')}</w:sdtContent></w:sdt>${t(' see ')}${field('HYPERLINK "https://a.example"', t('page'))}${t(' on ')}${field('DATE', t('2024'))}</w:p>`
    const src = await bareDocx(body)
    const hub = new CollabHub()
    const copies = [await open(hub, 'a', src, () => 0), await open(hub, 'b', src, () => 0)]
    await settle(copies)
    const sel = (x: Copy, what: string, over = true) => {
      const text = (x.st.blocks[0] as Paragraph).runs.map((r) => (r.t === 'text' ? r.text : '\uFFFC')).join('')
      const a = text.indexOf(what)
      const at = { a: { pa: '0', o: over ? a : a + what.length }, f: { pa: '0', o: a + what.length } }
      x.select(at)
      return at
    }
    const same = async () => {
      await settle(copies)
      const [a, ...rest] = await Promise.all(copies.map(xml))
      for (const b of rest) expect(b).toBe(a)
      return a
    }
    opInsert(copies[0].ed, sel(copies[0], 'form'), 'Ann')
    await copies[1].ed.setLink(null, sel(copies[1], 'page'))
    await same()
    opInsert(copies[1].ed, sel(copies[1], '2024', false), ' here')
    const out = await same()
    expect(out).toContain('<w:sdtContent><w:r><w:t xml:space="preserve">Ann</w:t></w:r></w:sdtContent>')
    expect(out).not.toContain('HYPERLINK')
    expect(out).toContain('<w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve"> here</w:t>')
    copies[1].ed.undo()
    copies[0].ed.undo()
    await same()
    copies.push(await open(hub, 'c', src, () => 0))
    await same()
    for (const x of copies) x.collab.close()
    for (const x of copies) x.client.destroy()
  })

  test('controls that show their prompt: random edits', async () => {
    const failed: string[] = []
    for (const seed of many ? seeds : Array.from({ length: 40 }, (_, i) => i + 1)) {
      const f = await run(seed, seed % 4 === 3, false, PROMPT_BODIES).catch((e) => `seed ${seed}: ${e.stack ?? e}`)
      if (f) failed.push(f)
    }
    if (failed.length) console.log(`${failed.length} seeds failed\n` + failed.slice(0, 5).join('\n\n'))
    expect(failed.length).toBe(0)
  }, 1_800_000)

  for (const [tables, fields] of [[false, false], [true, false], [false, true]])
    test(
      `${fields && !many ? 163 : seeds.length} seeds of random edits${tables ? ', with a table whose rows are put in and taken out' : ''}${fields ? ', among fields' : ''}`,
      async () => {
        const failed: string[] = []
        // (more of them among fields, where each edit beside a mark is its own case; with those that failed once)
        for (const seed of fields && !many ? [...Array.from({ length: 160 }, (_, i) => i + 1), 165, 327, 354] : seeds) {
          const f = await run(seed, tables, fields).catch((e) => `seed ${seed}: ${e.stack ?? e}`)
          if (f) failed.push(f)
        }
        if (failed.length) console.log(`${failed.length} seeds failed\n` + failed.slice(0, 5).join('\n\n'))
        expect(failed.length).toBe(0)
      },
      1_800_000,
    )
})

/** Find and Replace changes the text of a link, also the whole of it: it still goes where it went (#1262) */
import { afterEach, describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, Paragraph } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { docxToHtml, docxToMarkdown } from '../src/react/file/text'
import { findLive } from '../src/react/docx/track'
import { opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx } from './docx-builder'

const clients: DocumentClient[] = []
afterEach(() => clients.splice(0).forEach((c) => c.destroy()))

const LOOK = '<w:color w:val="0563C1"/><w:u w:val="single"/>'
const run = (text: string, rPr = '') => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`
const link = (id: string, ...inner: string[]) => `<w:hyperlink r:id="${id}">${inner.join('')}</w:hyperlink>`
const p = (...inner: string[]) => `<w:p>${inner.join('')}</w:p>`
const rel = (id: string) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://${id}.example/" TargetMode="External"/>`
const RELS = rel('one') + rel('two')
const mark = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  const settle = async () => {
    while (ed.busy) await Bun.sleep(1)
  }
  /** the paragraphs with their addresses, those of table cells too */
  const paras = (blocks: Block[] = st.blocks, at = ''): [string, Paragraph][] =>
    blocks.flatMap((b, i): [string, Paragraph][] => (b.t === 'p' ? [[at + i, b]] : b.t === 'tbl' ? b.rows.flatMap((r, y) => r.cells.flatMap((c, x) => paras(c.blocks, `${at}${i}.${y}.${x}.`))) : []))
  /** each run: its text, `<one>` for the link it is in, `*` where it is bold, `{ins}` / `{del}`; what looks alike is one run */
  const looks = () =>
    paras().map(([, x]) => {
      const out: [string, string][] = []
      for (const r of x.runs) {
        const [text, how] = r.t !== 'text' ? ['^', ''] : [r.text, (r.href ? `<${/\/\/(\w+)\.|#(.*)/.exec(r.href)?.slice(1).find(Boolean)}>` : '') + (r.s.b ? '*' : '') + (r.tc ? `{${r.tc.k}}` : '')]
        if (out.length && out[out.length - 1][1] === how) out[out.length - 1][0] += text
        else out.push([text, how])
      }
      return out.map(([t, how]) => t + how).join('|')
    })
  return {
    client,
    st,
    ed,
    looks,
    settle,
    paras,
    found: (q: string) => paras().flatMap(([pa, x]) => findLive(x.runs, q, Infinity).map(([a, b]) => ({ pa, a, b }))),
    saved: async () => (await settle(), load(await client.call('save'))),
  }
}
type Doc = Awaited<ReturnType<typeof load>>
const open = async (body: string) => load(await bareDocx(body, { rels: RELS }))
const sel = (pa: string, a: number, b: number): Sel => ({ a: { pa, o: a }, f: { pa, o: b } })

describe('Replace over the whole text of a link', () => {
  const body = p(run('We buy from '), link('one', run('North Mill', LOOK)), run('.')) + p(link('two', run('the page of North Mill', LOOK))) + p(link('one', run('North Mill', LOOK)))
  const want = ['We buy from |South Mill<one>|.', 'the page of South Mill<two>', 'South Mill<one>']

  test('All, and one after the other: the links stay, on screen, in the file, after Undo and Redo', async () => {
    for (const all of [true, false]) {
      const d = await open(body)
      const was = d.looks()
      if (all) d.ed.replaceAll(d.found('North Mill'), 'South Mill')
      else for (let m = d.found('North Mill')[0]; m; m = d.found('North Mill')[0]) expect(d.ed.replaceText(m.pa, m.a, m.b, 'South Mill')).toEqual({ pa: m.pa, o: m.a + 10 })
      expect(d.looks()).toEqual(want)
      expect((await d.saved()).looks()).toEqual(want)
      for (let i = all ? 1 : 3; i; i--) d.ed.undo()
      expect(d.looks()).toEqual(was)
      for (let i = all ? 1 : 3; i; i--) d.ed.redo()
      expect(d.looks()).toEqual(want)
      expect((await d.saved()).looks()).toEqual(want)
    }
  })

  test('suggesting: accepted, the link has the new text; rejected, the old', async () => {
    const d = await open(body)
    const was = d.looks()
    d.ed.setTracking(true)
    d.ed.replaceAll(d.found('North Mill'), 'South Mill')
    expect(d.looks()[2]).toBe('North Mill<one>{del}|South Mill<one>{ins}')
    for (const [accept, then] of [[true, want], [false, was]] as const) {
      const again = await d.saved()
      await again.ed.reviewAll(accept)
      expect(again.looks()).toEqual([...then])
      expect((await again.saved()).looks()).toEqual([...then])
    }
  })

  test.each([
    ['of two looks: that of the first', p(run('a '), link('one', run('c', `${LOOK}<w:b/>`), run('at', LOOK)), run(' z')), 'a |dog<one>*| z'],
    ['with text marked as deleted in it', p(run('a '), link('one', run('c', LOOK), `<w:del w:id="9" w:author="Z">${run('X', LOOK).replace(/w:t( |>)/g, 'w:delText$1')}</w:del>`, run('at', LOOK)), run(' z')), 'a |dog<one>|X<one>{del}| z'],
    ['two links side by side: each its own', p(link('one', run('cat', LOOK)), link('two', run('cat', LOOK))), 'dog<one>|dog<two>'],
    ['to a place in the document', p(`<w:hyperlink w:anchor="bm">${run('cat')}</w:hyperlink>`, run(' x')), 'dog<bm>| x'],
    ['a field', p(mark('begin'), '<w:r><w:instrText xml:space="preserve"> HYPERLINK "https://one.example/" </w:instrText></w:r>', mark('separate'), run('cat', LOOK), mark('end'), run(' z')), '^^^|dog<one>|^ z'],
    ['beside a note', p(link('one', run('cat', LOOK), '<w:r><w:footnoteReference w:id="2"/></w:r>'), run(' z')), 'dog<one>|^ z'],
    ['with the text after it: it begins in the link', p(link('one', run('ca', LOOK)), run('t z')), 'dog<one>| z'],
    ['with the text before it: it begins outside', p(run('a c'), link('one', run('at', LOOK)), run(' z')), 'a dog z'],
    ['in a cell', `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${p(link('one', run('cat', LOOK)))}</w:tc></w:tr></w:tbl>${p()}`, 'dog<one>'],
  ])('%s', async (_, body, want) => {
    const d = await open(body)
    d.ed.replaceAll(d.found('cat'), 'dog')
    expect(d.looks()[0]).toBe(want)
    expect((await d.saved()).looks()[0]).toBe(want)
  })

  test('what else the file says of the link stays', async () => {
    const d = await open(p(run('a '), `<w:sdt><w:sdtPr><w:alias w:val="k"/></w:sdtPr><w:sdtContent><w:hyperlink r:id="one" w:tooltip="tip">${run('cat', LOOK)}</w:hyperlink></w:sdtContent></w:sdt>`))
    d.ed.replaceAll(d.found('cat'), 'dog')
    await d.settle()
    const { ZipArchive } = await import('../src/core/zip')
    const { BlobSource } = await import('../src/core/source')
    const xml = await (await ZipArchive.open(new BlobSource(await d.client.call('save')))).text('word/document.xml')
    expect(xml).toContain('<w:sdtPr><w:alias w:val="k"/></w:sdtPr><w:sdtContent><w:hyperlink r:id="one" w:tooltip="tip">')
  })

  test('nothing put in its place: the link is gone; typed over: as before, it is gone too (#1113)', async () => {
    const d = await open(body)
    d.ed.replaceAll(d.found('North Mill'), '')
    expect(d.looks()).toEqual(['We buy from .', 'the page of <two>', ''])
    const t = await open(body)
    t.ed.input.lastSel = sel('2', 0, 10)
    opInsert(t.ed, t.ed.input.lastSel, 'South Mill')
    expect(t.looks()[2]).toBe('South Mill')
  })

  test('in a Markdown file and a web page', async () => {
    for (const [name, text, want] of [
      ['a.md', 'We buy from [North Mill](https://one.example/).\n', '[South Mill](https://one.example/)'],
      ['a.html', '<p>We buy from <a href="https://one.example/">North Mill</a>.</p>', '<a href="https://one.example/">South Mill</a>'],
    ]) {
      const d = await load(new File([text], name))
      d.ed.replaceAll(d.found('North Mill'), 'South Mill')
      expect(name === 'a.md' ? docxToMarkdown(d.st.blocks) : docxToHtml(d.st.blocks)).toContain(want)
    }
  })
})

/** a repeatable random number below `n` */
const dice = (seed: number) => (n: number) => {
  seed = (Math.imul(seed ^ (seed >>> 15), 0x2c1b3c6d) + 0x9e3779b9) | 0
  return ((seed ^ (seed >>> 13)) >>> 0) % n
}

/** paragraphs of links, marks and text, with the words sought among them */
function made(seed: number) {
  const of = dice(seed)
  const word = () => ['cat', 'cat', 'ca', 't', 'x cat', 'cat y', ' ', 'cats'][of(8)]
  const piece = (rPr: string) => (of(9) ? run(word(), rPr + (of(4) ? '' : '<w:b/>')) : ['<w:r><w:br/></w:r>', '<w:r><w:footnoteReference w:id="2"/></w:r>', '<w:r><w:tab/></w:r>'][of(3)])
  const some = (n: number, rPr = '') => Array.from({ length: 1 + of(n) }, () => piece(rPr)).join('')
  const para = () =>
    p(
      ...Array.from({ length: 1 + of(4) }, () => {
        const k = of(6)
        const l = link(of(2) ? 'one' : 'two', some(3, LOOK))
        if (k < 3) return l
        if (k === 3) return `<w:sdt><w:sdtPr/><w:sdtContent>${l}</w:sdtContent></w:sdt>`
        if (k === 4) return mark('begin') + '<w:r><w:instrText xml:space="preserve"> HYPERLINK "https://one.example/" </w:instrText></w:r>' + mark('separate') + some(2, LOOK) + mark('end')
        return some(3)
      }),
    )
  return Array.from({ length: 1 + of(3) }, () => (of(5) ? para() : `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${para()}</w:tc></w:tr></w:tbl>${p()}`)).join('')
}
/** a paragraph letter by letter, each with the link it is in */
const letters = (x: Paragraph) => x.runs.flatMap((r) => (r.t === 'text' ? [...r.text].map((c) => [c, r.href ?? ''] as [string, string]) : [['^', ''] as [string, string]]))

/** replaces each `cat` as a plain list of letters: the new ones are in the link of the first of the old */
function expected(d: Doc, text: string) {
  let whole = 0
  const out = d.paras().map(([pa, x]) => {
    const l = letters(x)
    for (const m of d.found('cat').filter((m) => m.pa === pa).reverse()) {
      const href = l[m.a][1]
      if (href && l[m.a - 1]?.[1] !== href && l[m.b]?.[1] !== href) whole++
      l.splice(m.a, m.b - m.a, ...[...text].map((c) => [c, href] as [string, string]))
    }
    return l
  })
  return { out, whole }
}

test('made-up documents: every match, against a plain list of letters', async () => {
  let whole = 0
  for (let seed = 1; seed <= Number(process.env.SEEDS ?? 60); seed++) {
    const d = await open(made(seed))
    const was = d.looks()
    const want = expected(d, 'dog')
    whole += want.whole
    d.ed.replaceAll(d.found('cat'), 'dog')
    const say = `seed ${seed}`
    expect([say, d.paras().map(([, x]) => letters(x))]).toEqual([say, want.out])
    const now = d.looks()
    expect([say, (await d.saved()).looks()]).toEqual([say, now])
    if (!d.ed.canUndo) continue
    d.ed.undo()
    expect([say, d.looks()]).toEqual([say, was])
    d.ed.redo()
    expect([say, d.looks()]).toEqual([say, now])
    const t = await open(made(seed))
    t.ed.setTracking(true)
    t.ed.replaceAll(t.found('cat'), 'dog')
    for (const [accept, then] of [[true, now], [false, was]] as const) {
      const again = await t.saved()
      await again.ed.reviewAll(accept)
      expect([say, accept, again.looks()]).toEqual([say, accept, then])
    }
  }
  // (that whole links are among the matches is not left to chance)
  expect(whole).toBeGreaterThan(20)
})

async function room(body: string, names: string[]) {
  const hub = new CollabHub()
  const all: (Doc & { collab: ReturnType<typeof startCollab> })[] = []
  for (const name of names) {
    const x = await open(body)
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
    all.push({ ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'r', user: { name } }) })
  }
  const same = async () => {
    for (let i = 0; i < 1500; i++) {
      await Bun.sleep(2)
      await Promise.all(all.map((c) => c.collab.session.idle()))
      if (all.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy && c.collab.session.rev === all[0].collab.session.rev)) return
    }
    throw new Error('did not settle')
  }
  await same()
  return { all, same, close: () => all.forEach((x) => x.collab.close()) }
}

test('in a room: two replace, a third types before and behind the link at the same moment; all copies and files are equal', async () => {
  for (const order of [[0, 1, 2], [2, 1, 0], [1, 2, 0]]) {
    const r = await room(p(run('We buy from '), link('one', run('North Mill', LOOK)), run('.')) + p(link('two', run('East Mill', LOOK))), ['A', 'B', 'C'])
    const was = r.all[0].looks()
    const steps = [
      () => r.all[0].ed.replaceAll(r.all[0].found('North Mill'), 'South Mill'),
      () => r.all[1].ed.replaceAll(r.all[1].found('East Mill'), 'West Mill'),
      () => {
        for (const o of [23, 0]) {
          r.all[2].ed.input.lastSel = sel('0', o, o)
          opInsert(r.all[2].ed, r.all[2].ed.input.lastSel, '!')
        }
      },
    ]
    for (const i of order) steps[i]()
    await r.same()
    const now = ['!We buy from |South Mill<one>|.!', 'West Mill<two>']
    for (const x of r.all) expect(x.looks()).toEqual(now)
    for (const x of r.all) expect((await x.saved()).looks()).toEqual(now)
    r.all[1].ed.undo()
    await r.same()
    for (const x of r.all) expect(x.looks()[1]).toEqual(was[1])
    r.close()
  }
})

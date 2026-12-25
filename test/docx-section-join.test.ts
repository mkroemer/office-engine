/**
 * The section breaks of a saved .docx are the ones the editor shows, in the same places, with the page setup and the
 * headers and footers they had, whatever became of the paragraphs that ended the sections (#141).
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { paraSpec } from '../src/core/docx/spec'
import type { Block, Paragraph, ParaSpec, SectionBreak } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para, table, wordPart, type DocxParts } from './docx-builder'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
/** a header of its own (`rH1`, `rH2`) for each section that names one */
const HEADERS: DocxParts = {
  files: { 'word/header1.xml': wordPart('hdr', para('First header')), 'word/header2.xml': wordPart('hdr', para('Second header')) },
  rels: [1, 2].map((n) => `<Relationship Id="rH${n}" Type="${REL}/header" Target="header${n}.xml"/>`).join(''),
  types: [1, 2].map((n) => `<Override PartName="/word/header${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`).join(''),
}
/** the properties of a section: a page `w` twips wide tells one from another */
const sect = (w: number, more = '', type = 'nextPage') =>
  `<w:sectPr>${more}<w:type w:val="${type}"/><w:pgSz w:w="${w}" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`
const header = (n: number) => `<w:headerReference w:type="default" r:id="rH${n}"/>`
const A = sect(10000, header(1))
const B = sect(11000, header(2), 'continuous')
const BREAK = '<w:r><w:br w:type="page"/></w:r>'
/** a paragraph with a page break between two texts */
const cut = (a: string, b: string, ppr = '') => para(a, ppr).replace('</w:p>', `${BREAK}<w:r><w:t>${b}</w:t></w:r></w:p>`)
/** in a content control */
const control = (xml: string) => `<w:sdt><w:sdtPr><w:tag w:val="c"/></w:sdtPr><w:sdtContent>${xml}</w:sdtContent></w:sdt>`

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}
type E = Awaited<ReturnType<typeof load>>
const settle = async (x: E) => {
  while (x.ed.busy) await Bun.sleep(0)
}

const said = (b: Block): string => {
  if (b.t === 'p') return (b.pb ? '^' : '') + runsText(b.runs as RRun[])
  if (b.t === 'tbl') return `[${b.rows.map((r) => r.cells.map((c) => c.blocks.map(said).join('/')).join('|')).join(';')}]`
  return `§${b.page.w * 20}`
}
/** what the editor shows, block by block: a break as § and the width of the section it ends */
const shows = (x: E) => x.st.blocks.map(said)
/** all a section break of the model says of the section it ends (`from`: only where it is kept) */
const breaks = (x: E) => x.st.blocks.filter((b): b is SectionBreak => b.t === 'sect').map(({ page, kind, sx }) => ({ page, kind, sx }))
const body = async (file: Blob) => new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(file))).bytes('word/document.xml'))
const sects = (xml: string) => xml.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g) ?? []

/** saves, twice: the file opens as what the editor shows, breaks included */
async function same(x: E) {
  await settle(x)
  const file = await x.client.call('save')
  const xml = await body(file)
  expect(await body(await x.client.call('save'))).toBe(xml)
  const again = await load(file)
  try {
    expect(shows(again)).toEqual(shows(x))
    expect(breaks(again)).toEqual(breaks(x))
  } finally {
    again.client.destroy()
  }
  return xml
}

const at = (a: number | string, o: number, f = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(f), o: p } })
const paste = (x: E, sel: Sel, html: string) => x.ed.pasteRich(sel, { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)

const doc = () => bareDocx(para('One') + para('Two', A) + para('Three') + para('Four', B) + para('Five'), HEADERS)
/** steps on the model, one after another; `done`: what the editor shows after them */
interface Case {
  name: string
  src?: () => Promise<Blob>
  steps: ((x: E) => void)[]
  done: string[]
  /** its undo goes wrong for a reason of its own (where a table of the file comes back; which part of a paragraph is meant) */
  oneWay?: boolean
}
const TAIL = ['Three', 'Four', '§11000', 'Five']
const CASES: Case[] = [
  { name: 'a selection from one paragraph into the one that ends a section, deleted', steps: [(x) => opDelete(x.ed, at(0, 1, 1, 1))], done: ['Owo', '§10000', ...TAIL] },
  { name: 'Backspace at the start of the paragraph that ends a section', steps: [(x) => opBackspace(x.ed, at(1, 0))], done: ['OneTwo', '§10000', ...TAIL] },
  { name: 'Delete at the end of the one before it', steps: [(x) => opDeleteForward(x.ed, at(0, 3))], done: ['OneTwo', '§10000', ...TAIL] },
  { name: 'the paragraph with the break deleted whole', steps: [(x) => opDelete(x.ed, at(0, 3, 1, 3))], done: ['One', '§10000', ...TAIL] },
  { name: 'the joined paragraph split again', steps: [(x) => opBackspace(x.ed, at(1, 0)), (x) => opEnter(x.ed, at(0, 4))], done: ['OneT', 'wo', '§10000', ...TAIL] },
  { name: 'split and joined again', steps: [(x) => opBackspace(x.ed, at(1, 0)), (x) => opEnter(x.ed, at(0, 4)), (x) => opBackspace(x.ed, at(1, 0))], done: ['OneTwo', '§10000', ...TAIL] },
  { name: 'the first half of a split joined to the paragraph before', steps: [(x) => opEnter(x.ed, at(1, 1)), (x) => opBackspace(x.ed, at(1, 0))], done: ['OneT', 'wo', '§10000', ...TAIL] },
  { name: 'lines pasted over the join', steps: [(x) => opInsert(x.ed, at(0, 1, 1, 1), 'x\ny\nz')], done: ['Ox', 'y', 'zwo', '§10000', ...TAIL] },
  { name: 'a paragraph taking the text of the next section', steps: [(x) => opDelete(x.ed, at(1, 1, 3, 2))], done: ['One', 'Tree', '§10000', 'Four', '§11000', 'Five'] },
  { name: 'a deletion over a break, up to a paragraph that ends a section too', steps: [(x) => opDelete(x.ed, at(1, 1, 4, 1))], done: ['One', 'Tour', '§10000', '', '§11000', 'Five'] },
  { name: 'a deletion over two breaks', steps: [(x) => opDelete(x.ed, at(0, 1, 6, 1))], done: ['Oive', '§10000', '', '§11000'] },
  {
    name: 'typing in the paragraph a deletion left for the second break, and splitting it',
    steps: [(x) => opDelete(x.ed, at(0, 1, 6, 1)), (x) => opInsert(x.ed, at(2, 0), 'new'), (x) => opEnter(x.ed, at(2, 1))],
    done: ['Oive', '§10000', 'n', 'ew', '§11000'],
  },
  {
    name: 'a paragraph with a page break in it that ends a section, split after the page break',
    src: () => bareDocx(para('One') + cut('Two', 'Too', A) + para('Three')),
    steps: [(x) => opEnter(x.ed, at(2, 1))],
    done: ['One', 'Two', '^T', 'oo', '§10000', 'Three'],
    oneWay: true,
  },
  {
    name: 'the same one joined to the paragraph before it, then split after the page break',
    src: () => bareDocx(para('One') + cut('Two', 'Too', A) + para('Three')),
    steps: [(x) => opBackspace(x.ed, at(1, 0)), (x) => opEnter(x.ed, at(1, 1))],
    done: ['OneTwo', '^T', 'oo', '§10000', 'Three'],
    oneWay: true,
  },
  {
    name: 'a table in between',
    src: () => bareDocx(para('One') + table([['a']]) + para('Two', A) + para('Three')),
    steps: [(x) => opDelete(x.ed, at(0, 1, 2, 1))],
    done: ['Owo', '§10000', 'Three'],
    oneWay: true,
  },
  {
    name: 'paragraphs with a page break in the middle, one of them left for its section break',
    src: () => bareDocx(para('One') + para('Two', A) + cut('Three', 'Tee') + cut('Four', 'Too', B) + para('Five'), HEADERS),
    steps: [(x) => opDelete(x.ed, at(0, 1, 8, 1))],
    done: ['Oive', '§10000', '', '§11000'],
  },
  {
    name: 'a paragraph with a page break in the middle joined to the one after the break',
    src: () => bareDocx(cut('One', 'Oo', A) + para('Two', B) + para('Three'), HEADERS),
    steps: [(x) => opDelete(x.ed, at(0, 1, 3, 1))],
    done: ['Owo', '§10000', '', '§11000', 'Three'],
  },
  {
    name: 'a paragraph in a content control left for its section break, others around it gone',
    src: () => bareDocx(para('One') + para('Two', A) + para('Three') + control(para('Four', B)) + para('Five'), HEADERS),
    steps: [(x) => opDelete(x.ed, at(0, 1, 6, 1))],
    done: ['Oive', '§10000', '', '§11000'],
  },
  {
    name: 'a paragraph split in a content control, the first half gone with what is before the control',
    src: () => bareDocx(para('One') + para('Two', A) + control(para('Four', B)) + para('Five'), HEADERS),
    steps: [(x) => opEnter(x.ed, at(3, 2)), (x) => opDelete(x.ed, at(0, 1, 3, 1))],
    done: ['Oo', '§10000', 'ur', '§11000', 'Five'],
  },
  {
    name: 'a content control and a bookmark between the joined paragraphs',
    src: () => bareDocx(control(para('One')) + '<w:bookmarkStart w:id="1" w:name="b"/>' + para('Two', A) + '<w:bookmarkEnd w:id="1"/>' + para('Three'), HEADERS),
    steps: [(x) => opBackspace(x.ed, at(1, 0))],
    done: ['OneTwo', '§10000', 'Three'],
  },
  {
    name: 'a table put after the paragraph that ends a section',
    steps: [
      (x) => {
        ;(x.ed.input as { sel: () => Sel | null }).sel = () => at(1, 3)
        x.ed.insertTable(1, 1)
      },
    ],
    done: ['One', 'Two', '[]', '', '§10000', ...TAIL],
  },
  {
    name: 'the first paragraph in a content control',
    src: () => bareDocx(`<w:sdt><w:sdtPr><w:tag w:val="c"/></w:sdtPr><w:sdtContent>${para('In') + para('One')}</w:sdtContent></w:sdt>` + para('Two', A) + para('Three')),
    steps: [(x) => opBackspace(x.ed, at(2, 0))],
    done: ['In', 'OneTwo', '§10000', 'Three'],
  },
]

describe('section breaks of joined paragraphs', () => {
  for (const { name, src = doc, steps, done, oneWay } of CASES)
    for (const waits of [true, false])
      test(`${name}: the file has the breaks the editor shows${waits ? '' : ' (steps made before the worker answers)'}`, async () => {
        const file = await src()
        const x = await load(file)
        const pause = async () => (waits ? void (await same(x)) : undefined)
        const was = shows(x)
        await pause()
        for (const step of steps) {
          step(x)
          await pause()
        }
        expect(shows(x)).toEqual(done)
        await same(x)
        if (oneWay) return x.client.destroy()
        for (const _ of steps) {
          x.ed.undo()
          await pause()
        }
        expect(shows(x)).toEqual(was)
        expect(await same(x)).toBe(await body(file))
        for (const _ of steps) {
          x.ed.redo()
          await pause()
        }
        expect(shows(x)).toEqual(done)
        await same(x)
        for (const _ of steps) x.ed.undo()
        await same(x)
        x.client.destroy()
      })

  test('undone, the file is the one opened', async () => {
    const src = await doc()
    const x = await load(src)
    opDelete(x.ed, at(0, 1, 6, 1))
    await settle(x)
    x.ed.undo()
    await settle(x)
    expect(await body(await x.client.call('save'))).toBe(await body(src))
    x.client.destroy()
  })

  test('the section properties are written as the file has them', async () => {
    const x = await load(await doc())
    opBackspace(x.ed, at(1, 0))
    await settle(x)
    expect(sects(await same(x)).slice(0, 2)).toEqual([A, B])
    x.client.destroy()
  })

  test('a break is written with the namespaces declared on what it leaves', async () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    // the prefixes as the file has them, the relationships' declared on the paragraph properties, the paragraph, or what it is in
    const two = para('Two', A)
    const other = `<x:p xmlns:x="${W}" xmlns:q="${REL}">${two.slice(5, -6).replace(/<(\/?)w:/g, '<$1x:').replace(/ w:/g, ' x:').replace('r:id', 'q:id')}</x:p>`
    const plain = `<p xmlns="${W}" xmlns:r='${REL}'>${two.slice(5, -6).replace(/<(\/?)w:/g, '<$1')}</p>`
    const sources = [
      two.replace('<w:pPr>', `<w:pPr xmlns:r="${REL}">`),
      `<w:sdt xmlns:r="${REL}"><w:sdtContent>${two}</w:sdtContent></w:sdt>`,
      other,
      plain,
    ]
    for (const src of sources) {
      const xml = wordPart('document', `<w:body>${para('One') + src + para('Three')}<w:sectPr/></w:body>`).replace(` xmlns:r="${REL}"`, '')
      const x = await load(await bareDocx('', { ...HEADERS, files: { ...HEADERS.files, 'word/document.xml': xml } }))
      expect(shows(x)).toEqual(['One', 'Two', '§10000', 'Three'])
      opBackspace(x.ed, at(1, 0))
      expect(shows(x)).toEqual(['OneTwo', '§10000', 'Three'])
      const saved = await same(x)
      const [, joined] = /<w:p>(<w:pPr>.*?<\/w:pPr>)/.exec(saved)!
      const [, prefix] = /<(?:\w+:)?headerReference [^>]*?(\w+):id="rH1"/.exec(joined)!
      expect(joined).toContain(`xmlns:${prefix}=${src === plain ? `'${REL}'` : `"${REL}"`}`)
      if (src === other) expect(joined).toContain(`<x:sectPr xmlns:x="${W}"`)
      if (src === plain) expect(joined).toContain(`<sectPr xmlns="${W}"`)
      x.client.destroy()
    }
  })

  test('a paragraph left for a break stays in its content control, or out of the one before', async () => {
    const inside = (xml: string) => sects(/<w:sdtContent>([\s\S]*)<\/w:sdtContent>/.exec(xml)![1])
    for (const [src, held] of [
      [control(para('In') + para('One')) + para('Two', A) + para('Three') + para('Four', B) + para('Five'), [A]],
      [para('In') + para('One') + para('Two', A) + control(para('Three') + para('Four', B)) + para('Five'), [B]],
    ] as const) {
      const x = await load(await bareDocx(src, HEADERS))
      opDelete(x.ed, at(1, 1, 5, 1))
      expect(shows(x)).toEqual(['In', 'Oour', '§10000', '', '§11000', 'Five'])
      expect(inside(await same(x))).toEqual([...held])
      x.client.destroy()
    }
  })

  test('a paragraph that comes back on its own follows the one it followed, wherever that is by now', async () => {
    const x = await load(await bareDocx(['One', 'Two', 'Three'].map((t) => para(t)).join('')))
    const [one, two, three] = x.st.blocks.map((b) => paraSpec([b as Paragraph]))
    const four = { ...three, pid: 1000, pristine: false, parts: two.parts }
    const edit = (anchor: number, list: ParaSpec[], remove?: number[]) => x.client.call('docx.edit', { anchor, list, remove })
    // (kept from its own place by the second one, until that is gone)
    await edit(one.pid, [one, three, four])
    await edit(four.pid, [])
    await edit(two.pid, [])
    await edit(three.pid, [three])
    await edit(four.pid, [four])
    const again = await load(await x.client.call('save'))
    expect(shows(again)).toEqual(['One', 'Three', 'Two'])
    again.client.destroy()
    x.client.destroy()
  })

  test('page setup, header and first page changed after the join reach the section', async () => {
    const x = await load(await doc())
    opDelete(x.ed, at(0, 1, 1, 1))
    await x.ed.setPage({ ml: 100 })
    await x.ed.setHeaderFooter({ parts: { footer: [{ text: 'New footer' }] }, titlePg: true })
    await settle(x)
    const all = sects(await body(await x.client.call('save')))
    expect(all.length).toBe(3)
    for (const s of all) {
      expect(s).toContain('w:left="2000"')
      expect(s).toContain('<w:footerReference')
      expect(s).toContain('<w:titlePg/>')
    }
    expect(all[0]).toContain('w:w="10000"')
    expect(all[0]).toContain(header(1))
    for (let i = 0; i < 2; i++) x.ed.undo()
    await Bun.sleep(5)
    await settle(x)
    const back = sects(await body(await x.client.call('save')))
    expect(back.length).toBe(3)
    for (const s of back) {
      expect(s).toContain('w:left="1440"')
      expect(s).not.toContain('<w:titlePg/>')
    }
    expect(back[0]).toContain(header(1))
    x.client.destroy()
  })

  test('an edit of a paragraph looks at what is next to it, not at the whole document', async () => {
    const x = await load(await bareDocx(para('abcd').repeat(2000) + para('Two', A) + para('Three')))
    let reads = 0
    x.st.blocks = new Proxy(x.st.blocks, { get: (t, k, self) => (typeof k === 'string' && /^\d/.test(k) && reads++, Reflect.get(t, k, self)) })
    opInsert(x.ed, at(1000, 1), 'X')
    opInsert(x.ed, at(1000, 0, 1000, 1), 'Y')
    expect(reads).toBeLessThan(200)
    x.client.destroy()
  })

  test('a paragraph pasted at the end of one that ends a section ends it now', async () => {
    const x = await load(await doc())
    paste(x, at(1, 3), '<p>p</p><p>q</p>')
    await Bun.sleep(5)
    expect(shows(x)).toEqual(['One', 'Twop', 'q', '§10000', ...TAIL])
    await same(x)
    paste(x, at(1, 4), '<table><tr><td>t</td></tr></table>')
    await Bun.sleep(5)
    expect(shows(x)).toEqual(['One', 'Twop', '[t]', '', 'q', '§10000', ...TAIL])
    await same(x)
    x.client.destroy()
  })

  test('a deletion from a paragraph a page break cuts over a table: taken back, made again and taken back, wherever it starts and ends', async () => {
    const src = await bareDocx(cut('One', 'Oo') + table([['t']]) + para('Two') + para('End'))
    for (const [i, len] of [[0, 3], [1, 2]] as const)
      for (let from = 0; from <= len; from++)
        for (let to = 0; to <= 3; to++) {
          const x = await load(src)
          const state = async () => [shows(x), await same(x)]
          const start = await state()
          opDelete(x.ed, at(i, from, 3, to))
          const gone = await state()
          for (const [k, want] of [['undo', start], ['redo', gone], ['undo', start]] as const) {
            x.ed[k]()
            expect([i, from, to, k, ...(await state())]).toEqual([i, from, to, k, ...want])
          }
          x.client.destroy()
        }
  })
})

describe('section breaks of joined paragraphs, several editors', () => {
  async function room(src: Blob, n = 2) {
    const hub = new CollabHub()
    const open = async (name: string) => {
      const x = await load(src)
      registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
      return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name } }) }
    }
    const all: Awaited<ReturnType<typeof open>>[] = []
    for (let i = 0; i < n; i++) all.push(await open('u' + i))
    const quiet = async () => {
      for (let i = 0; i < 500; i++) {
        await Bun.sleep(3)
        await Promise.all(all.map((x) => x.collab.session.idle()))
        if (all.every((x) => !x.ed.busy && x.collab.pending === 0 && x.collab.status === 'live') && new Set(all.map((x) => x.collab.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    /** every copy, and one made from the room's history, holds and saves the same document: what it shows */
    const agree = async () => {
      await quiet()
      const xml = await same(all[0])
      const digest = await all[0].client.direct('collab.digest')
      for (const x of all.slice(1)) {
        expect(shows(x)).toEqual(shows(all[0]))
        expect(await same(x)).toBe(xml)
        expect(await x.client.direct('collab.digest')).toBe(digest)
      }
      const late = await load(src)
      registerHost(late.client, 'docx', { editor: late.ed, st: late.st })
      const snap = await compact(late.client, { batches: hub.rooms.get('d')!.log })
      expect(shows(late)).toEqual(shows(all[0]))
      expect(await late.client.direct('collab.digest')).toBe(digest)
      const joined = await load(src)
      registerHost(joined.client, 'docx', { editor: joined.ed, st: joined.st })
      await compact(joined.client, { from: structuredClone(snap), batches: [] })
      expect(shows(joined)).toEqual(shows(all[0]))
      expect(await joined.client.direct('collab.digest')).toBe(digest)
      late.client.destroy()
      joined.client.destroy()
    }
    /**
     * every copy, its file, and one made from a snapshot shows `want`. (Not `agree`: one who joins by a snapshot has a
     * table of the file that came back in another form.)
     */
    const alike = async (want: string) => {
      await quiet()
      for (const x of all) expect(shows(x).join(' ')).toBe(want)
      const xml = await same(all[0])
      for (const x of all.slice(1)) expect(await same(x)).toBe(xml)
      const [late, joined] = [await load(src), await load(src)]
      for (const x of [late, joined]) registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
      const snap = await compact(late.client, { batches: hub.rooms.get('d')!.log })
      await compact(joined.client, { from: structuredClone(snap), batches: [] })
      expect(shows(joined).join(' ')).toBe(want)
      late.client.destroy()
      joined.client.destroy()
    }
    const close = () => all.forEach((x) => (x.collab.close(), x.client.destroy()))
    await quiet()
    return { all, quiet, agree, alike, close }
  }

  for (const { name, src = doc, steps, done, oneWay } of CASES)
    test(`${name}: every copy has it`, async () => {
      const r = await room(await src())
      const [a] = r.all
      for (const step of steps) step(a)
      await r.agree()
      expect(shows(a)).toEqual(done)
      if (oneWay) return r.close()
      for (const _ of steps) a.ed.undo()
      await r.agree()
      for (const _ of steps) a.ed.redo()
      await r.agree()
      r.close()
    })

  test('one joins the paragraph that ends a section while the other splits it', async () => {
    for (const first of [0, 1]) {
      const r = await room(await doc())
      const both = [() => opBackspace(r.all[0].ed, at(1, 0)), () => opEnter(r.all[1].ed, at(1, 1))]
      both[first]()
      both[1 - first]()
      await r.agree()
      expect(shows(r.all[0]).filter((s) => s.startsWith('§'))).toEqual(['§10000', '§11000'])
      r.close()
    }
  })

  test('one takes a deletion over paragraphs with a page break back, and makes it again, while the other types', async () => {
    for (const first of [0, 1]) {
      const r = await room(await bareDocx(cut('One', 'Oo') + para('Two', A) + cut('Four', 'Too', B) + para('Five') + para('End'), HEADERS))
      const [a, b] = r.all
      opDelete(a.ed, at(0, 1, 7, 1))
      await r.quiet()
      const steps = [[() => a.ed.undo(), () => opInsert(b.ed, at(0, 0), 'x')], [() => a.ed.redo(), () => opInsert(b.ed, at(3, 0), 'y')]]
      for (const both of steps) {
        both[first]()
        both[1 - first]()
        await r.agree()
      }
      r.close()
    }
  })

  /** One, Two and Three, each but the last the end of a section: A deletes from One into Two, B edits, A takes it back and makes it again */
  const three = para('One', A) + para('Two', B) + para('Three')
  const cutLast = para('One', A) + cut('Two', 'Too', B) + para('Three')
  const four = para('One', A) + para('Two', B) + para('Three', sect(12000)) + para('Four')
  const type = (i: number, o: number, s: string) => (x: E) => opInsert(x.ed, at(i, o), s)
  for (const [name, src, end, theirs, undone, redone] of [
    ['types in the paragraph left empty', three, at(2, 1), [type(2, 0, 'x')], 'One §10000 xTwo §11000 Three', 'Owo §10000 x §11000 Three'],
    ['types in the joined paragraph', three, at(2, 1), [type(0, 1, 'x')], 'Oxne §10000 Two §11000 Three', 'Oxwo §10000  §11000 Three'],
    ['types in both', three, at(2, 1), [type(0, 1, 'x'), type(2, 0, 'y')], 'Oxne §10000 yTwo §11000 Three', 'Oxwo §10000 y §11000 Three'],
    ['splits the paragraph left empty', three, at(2, 1), [type(2, 0, 'xy'), (x: E) => opEnter(x.ed, at(2, 1))], 'One §10000 xTwo y §11000 Three', 'Owo §10000 x y §11000 Three'],
    // (the o is Two's, and their split is before it)
    ['splits the joined paragraph', three, at(2, 1), [(x: E) => opEnter(x.ed, at(0, 2))], 'One §10000 Tw o §11000 Three', 'Ow o §10000  §11000 Three'],
    // (they took the o out, and joined hree to the w)
    ['deletes from the joined paragraph over the one left empty', three, at(2, 1), [(x: E) => opDelete(x.ed, at(0, 2, 4, 1))], 'One §10000 Twhree §11000', undefined],
    ['types in the first of several left empty', four, at(6, 1), [type(2, 0, 'x')], 'One §10000 xTwo §11000 Three §12000 Four', 'Oour §10000 x §11000  §12000'],
    ['splits the first of several left empty', four, at(4, 1), [type(2, 0, 'xy'), (x: E) => opEnter(x.ed, at(2, 1))], 'One §10000 xTwo y §11000 Three §12000 Four', 'Ohree §10000 x y §11000  §12000 Four'],
    ['types in what is left of a paragraph with a page break', cutLast, at(3, 1), [type(2, 0, 'x')], 'One §10000 xTwo ^Too §11000 Three', undefined],
  ] as const)
    test(`undo and redo of a deletion after another ${name}`, async () => {
      const r = await room(await bareDocx(src, HEADERS))
      const [a, b] = r.all
      opDelete(a.ed, { a: at(0, 1).a, f: end.a })
      await r.quiet()
      for (const step of theirs) step(b)
      await r.agree()
      a.ed.undo()
      await r.agree()
      expect(shows(a).join(' ')).toBe(undone)
      a.ed.redo()
      await r.agree()
      if (redone !== undefined) expect(shows(a).join(' ')).toBe(redone)
      a.ed.undo()
      await r.agree()
      r.close()
    })

  /** a deletion from One into Two */
  const overBreak = (x: E) => opDelete(x.ed, at(0, 1, 2, 1))
  for (const [name, src, theirs, undone, redone] of [
    ['types a text that starts with what was deleted', three, type(2, 0, 'Two more'), 'One §10000 Two moreTwo §11000 Three', 'Owo §10000 Two more §11000 Three'],
    ['types the very text that was deleted', three, type(2, 0, 'Two'), 'One §10000 TwoTwo §11000 Three', 'Owo §10000 Two §11000 Three'],
    ['types a text with the letter that was deleted', para('One', A) + para('A', B) + para('Three'), type(2, 0, 'A new section'), 'One §10000 A new sectionA §11000 Three', 'O §10000 A new section §11000 Three'],
    ['moves other text of the same letters there', para('One', A) + para('Two', B) + para('XTwo'), (x: E) => opDelete(x.ed, at(2, 0, 4, 1)), 'One §10000 TwoTwo §11000', 'Owo §10000 Two §11000'],
    ['types the joined text before it', three, type(0, 0, 'Owo'), 'OwoOne §10000 Two §11000 Three', 'OwoOwo §10000  §11000 Three'],
    ['types what One had after the O', three, type(0, 1, 'ne'), 'Onene §10000 Two §11000 Three', 'Onewo §10000  §11000 Three'],
    ['types a letter next to the same one', three, type(0, 1, 'w'), 'Owne §10000 Two §11000 Three', 'Owwo §10000  §11000 Three'],
    ['deletes a letter next to the same one', para('Oone', A) + para('Two', B) + para('Three'), (x: E) => opDelete(x.ed, at(0, 0, 0, 1)), 'one §10000 Two §11000 Three', 'wo §10000  §11000 Three'],
  ] as const)
    test(`undo and redo in turn after another ${name}: only the text of the deletion comes and goes`, async () => {
      const r = await room(await bareDocx(src, HEADERS))
      const [a, b] = r.all
      overBreak(a)
      await r.quiet()
      theirs(b)
      await r.agree()
      for (const [k, want] of [['undo', undone], ['redo', redone], ['undo', undone], ['redo', redone]] as const) {
        a.ed[k]()
        await r.agree()
        expect(shows(a).join(' ')).toBe(want)
      }
      r.close()
    })

  test('the undo of a letter another has deleted already does not take the same letter next to it', async () => {
    const r = await room(await bareDocx(para('One', A) + para('ccc') + para('Three'), HEADERS))
    const [a, b] = r.all
    opInsert(a.ed, at(2, 2), 'c')
    await r.quiet()
    opDelete(b.ed, at(2, 2, 2, 4))
    await r.agree()
    a.ed.undo()
    await r.agree()
    expect(shows(a).join(' ')).toBe('One §10000 cc Three')
    r.close()
  })

  const format = (sel: Sel) => (x: E) => {
    ;(x.ed.input as { sel: () => Sel | null }).sel = () => sel
    x.ed.format({ b: true }, { b: true })
  }
  for (const [name, theirs, undone, back] of [
    ['typing in the paragraph left empty', type(2, 0, 'Two more'), 'One §10000 Two moreTwo §11000 Three', 'One §10000 Two §11000 Three'],
    ['typing in the joined one', type(0, 1, 'x'), 'Oxne §10000 Two §11000 Three', 'One §10000 Two §11000 Three'],
    ['typing in a paragraph the deletion did not touch', type(4, 0, 'x'), 'One §10000 Two §11000 xThree', 'One §10000 Two §11000 Three'],
    ['a deletion', (x: E) => opDelete(x.ed, at(0, 0, 0, 1)), 'ne §10000 Two §11000 Three', 'One §10000 Two §11000 Three'],
    ['Enter', (x: E) => opEnter(x.ed, at(2, 0)), 'One §10000 Two  §11000 Three', 'One §10000 Two §11000 Three'],
    // (a look: what it is taken back from is another text now, it stays)
    ['formatting', format(at(0, 0, 0, 1)), 'One §10000 Two §11000 Three', 'One §10000 Two §11000 Three'],
    ['formatting of a paragraph the deletion did not touch', format(at(4, 0, 4, 5)), 'One §10000 Two §11000 Three', 'One §10000 Two §11000 Three'],
  ] as const)
    test(`an undo gave text back, then the other editor takes back ${name}: the text stays`, async () => {
      const r = await room(await bareDocx(three, HEADERS))
      const [a, b] = r.all
      overBreak(a)
      await r.quiet()
      theirs(b)
      await r.agree()
      a.ed.undo()
      await r.agree()
      expect(shows(a).join(' ')).toBe(undone)
      for (const [k, want] of [['undo', back], ['redo', undone], ['undo', back]] as const) {
        b.ed[k]()
        await r.agree()
        expect(shows(a).join(' ')).toBe(want)
      }
      r.close()
    })

  test('an undo still takes back a split and a look when the deletion over the paragraph was taken back', async () => {
    for (const theirs of [(x: E) => opEnter(x.ed, at(2, 1)), format(at(2, 0, 2, 3))]) {
      const r = await room(await bareDocx(three, HEADERS))
      const [a, b] = r.all
      const file = await body(await b.client.call('save'))
      theirs(b)
      await r.agree()
      overBreak(a)
      await r.agree()
      a.ed.undo()
      await r.agree()
      b.ed.undo()
      await r.agree()
      expect(shows(a).join(' ')).toBe('One §10000 Two §11000 Three')
      expect(await body(await b.client.call('save'))).toBe(file)
      r.close()
    }
  })

  test('typing on after another took their deletion back is a step of its own', async () => {
    const r = await room(await bareDocx(three, HEADERS))
    const [a, b] = r.all
    overBreak(a)
    await r.quiet()
    opInsert(b.ed, at(2, 0), 'x')
    await r.quiet()
    a.ed.undo()
    await r.quiet()
    opInsert(b.ed, at(2, 1), 'y')
    await r.agree()
    b.ed.undo()
    await r.agree()
    expect(shows(a).join(' ')).toBe('One §10000 xTwo §11000 Three')
    b.ed.undo()
    await r.agree()
    expect(shows(a).join(' ')).toBe('One §10000 Two §11000 Three')
    r.close()
  })

  test('a redo that joins a paragraph another has taken text out of since leaves no copy of it', async () => {
    const r = await room(await bareDocx(three, HEADERS))
    const [a, b] = r.all
    opInsert(b.ed, at(4, 0), 'x')
    await r.quiet()
    opDelete(a.ed, at(2, 0, 4, 2))
    await r.quiet()
    a.ed.undo()
    await r.agree()
    b.ed.undo()
    await r.agree()
    expect(shows(a).join(' ')).toBe('One §10000 Two §11000 Three')
    a.ed.redo()
    await r.agree()
    expect(shows(a).join(' ')).toBe('One §10000 hree §11000')
    a.ed.undo()
    await r.agree()
    expect(shows(a).join(' ')).toBe('One §10000 Two §11000 Three')
    r.close()
  })

  test('the undo of a table keeps what another typed in the paragraph after it', async () => {
    for (const [o, i, want] of [[1, 2, 'Oxne'], [0, 2, 'xOne'], [3, 2, 'One x']] as const) {
      const r = await room(await bareDocx(three, HEADERS))
      const [a, b] = r.all
      paste(a, at(0, o), '<table><tr><td>T</td></tr></table>')
      await Bun.sleep(5)
      await r.quiet()
      opInsert(b.ed, at(i, 0), 'x')
      await r.agree()
      const both = shows(a)
      a.ed.undo()
      await r.agree()
      expect(shows(a).join(' ')).toBe(`${want} §10000 Two §11000 Three`)
      a.ed.redo()
      await r.agree()
      expect(shows(a)).toEqual(both)
      r.close()
    }
  })

  test('the undo of a table pasted into a paragraph keeps what another typed in its second half', async () => {
    for (const [o, want] of [[0, 'Txwo'], [1, 'Twxo'], [2, 'Twox']] as const) {
      const r = await room(await bareDocx(para('One') + table([['t']]) + para('Two') + para('End')))
      const [a, b] = r.all
      paste(a, at(2, 1), '<table><tr><td>new</td></tr></table>')
      await Bun.sleep(5)
      await r.quiet()
      opInsert(b.ed, at(4, o), 'x')
      await r.agree()
      const both = shows(a)
      expect(both.length).toBe(6)
      a.ed.undo()
      await r.agree()
      expect(shows(a)).toEqual(['One', '[t]', want, 'End'])
      a.ed.redo()
      await r.agree()
      expect(shows(a)).toEqual(both)
      r.close()
    }
  })

  test('a deletion over a table, taken back and made again, keeps what another typed after it in between', async () => {
    for (const [o, typed] of [[0, 'YOUTwo'], [3, 'TwoYOU']] as const) {
      const r = await room(await bareDocx(para('One') + table([['t']]) + para('Two') + para('End')))
      const [a, b] = r.all
      opDelete(a.ed, at(0, 1, 2, 1))
      await r.alike('Owo End')
      a.ed.undo()
      await r.alike('One [t] Two End')
      opInsert(b.ed, at(2, o), 'YOU')
      await r.alike(`One [t] ${typed} End`)
      for (let i = 0; i < 2; i++) {
        a.ed.redo()
        // (what they typed is no part of what was deleted: it stays where it is among the letters left)
        await r.alike(o ? 'OwoYOU End' : 'OYOUwo End')
        a.ed.undo()
        await r.alike(`One [t] ${typed} End`)
      }
      r.close()
    }
  })

  // At the same moment A deletes from Alpha over the table (or the section break) and B from what A deletes to the
  // paragraph after it: B's edit holds a paragraph A's step has taken away. It is not A's when A takes the step back and
  // makes it again, whatever its text reads like.
  const T = table([['t']])
  const end = para('End')
  for (const [name, src, mine, theirs, both, undone, opened] of [
    ['a text that is a part of the deleted one', para('Alpha') + T + para('Subtotal') + para('total') + end, at(0, 5, 2, 8), at(2, 0, 3, 0), 'Alpha total End', 'Alpha [t] total End', 'Alpha Subtotal total End'],
    ['a text without a letter of it', para('Alpha') + T + para('Bbbb') + para('ccc') + end, at(0, 5, 2, 4), at(2, 0, 3, 0), 'Alpha ccc End', 'Alpha [t] ccc End', 'Alpha Bbbb ccc End'],
    ['the same text', para('Alpha') + T + para('total') + para('total') + end, at(0, 5, 2, 5), at(2, 0, 3, 0), 'Alpha total End', 'Alpha [t] total End', 'Alpha total total End'],
    ['a part of each', para('Alpha') + T + para('Subtotal') + para('total') + end, at(0, 2, 2, 3), at(2, 2, 3, 2), 'Altotal Sutal End', 'Alpha [t] Sutal End', 'Altotal Subtotal total End'],
    ['paragraphs and a table between', para('Alpha') + para('x') + T + para('y') + para('Subtotal') + para('total') + end, at(0, 5, 4, 8), at(4, 0, 5, 0), 'Alpha total End', 'Alpha x [t] y total End', 'Alpha Subtotal total End'],
    ['more than A deletes', para('Alpha') + T + para('Subtotal') + para('mid') + para('total') + end, at(0, 5, 2, 8), at(2, 0, 4, 0), 'Alpha total End', 'Alpha [t] total End', 'Alpha Subtotal mid total End'],
    ['a section break for the table', para('Alpha', A) + para('Subtotal') + para('total') + end, at(0, 2, 2, 3), at(2, 2, 3, 2), 'Altotal §10000 Sutal End', 'Alpha §10000 Sutal End', 'Altotal §10000 Subtotal total End'],
    ['a deleted paragraph with a page break', para('Alpha') + T + cut('Sub', 'total') + para('total') + end, at(0, 5, 3, 5), at(2, 0, 4, 0), 'Alpha total End', 'Alpha [t] total End', 'Alpha Sub ^total total End'],
    ['a page break in what stays', para('Alpha') + T + para('Subtotal') + cut('to', 'tal') + end, at(0, 5, 2, 8), at(2, 0, 4, 0), 'Alpha tal End', 'Alpha [t] tal End', 'Alpha Subtotal to ^tal End'],
  ] as const)
    test(`two overlapping deletions at once, ${name}: undo and redo of one leave the paragraph of the other`, async () => {
      const r = await room(await bareDocx(src, HEADERS))
      const [a, b] = r.all
      opDelete(a.ed, mine)
      opDelete(b.ed, theirs)
      await r.alike(both)
      for (let i = 0; i < 2; i++) {
        a.ed.undo()
        await r.alike(undone)
        a.ed.redo()
        await r.alike(both)
      }
      // (and it can still be taken back)
      b.ed.undo()
      await r.alike(opened)
      // so it stays now, with the text that B has given it back
      a.ed.undo()
      a.ed.redo()
      await r.alike(opened)
      r.close()
    })

  test('two overlapping deletions at once: a paragraph the other has given back in between goes with the redo', async () => {
    const r = await room(await bareDocx(para('Alpha') + T + para('Subtotal') + para('total') + end))
    const [a, b] = r.all
    opDelete(a.ed, at(0, 5, 2, 8))
    opDelete(b.ed, at(2, 0, 3, 0))
    await r.quiet()
    a.ed.undo()
    await r.quiet()
    b.ed.undo()
    await r.alike('Alpha [t] Subtotal total End')
    a.ed.redo()
    await r.alike('Alpha total End')
    a.ed.undo()
    await r.alike('Alpha [t] Subtotal total End')
    r.close()
  })

  test('a redo leaves the text another has joined to a paragraph that the undo brought back', async () => {
    const r = await room(await bareDocx(para('Alpha') + T + para('Subtotal') + para('total') + end))
    const [a, b] = r.all
    opDelete(a.ed, at(0, 5, 2, 8))
    await r.quiet()
    a.ed.undo()
    await r.quiet()
    opDelete(b.ed, at(2, 0, 3, 0))
    await r.alike('Alpha [t] total End')
    a.ed.redo()
    await r.alike('Alpha total End')
    r.close()
  })

  // A deletes over the table and takes it back, B then joins paragraphs, A does it again: what B put to a paragraph
  // stays, what is left of A's own text goes
  for (const [name, doc, mine, theirs, joined, redone, undone] of [
    ['which adds nothing', para('XYZ'), at(0, 5, 2, 8), [(x: E) => opDelete(x.ed, at(2, 7, 3, 3))], 'Alpha [t] Subtota End', 'Alpha End', 'Alpha [t] Subtota End'],
    ['of all the text of both', para('XYZ'), at(0, 5, 2, 3), [(x: E) => opDelete(x.ed, at(2, 8, 3, 0))], 'Alpha [t] SubtotalXYZ End', 'Alphatotal XYZ End', 'Alpha [t] SubtotalXYZ End'],
    ['over another table', T + para('XYZ'), at(0, 5, 2, 3), [(x: E) => opDelete(x.ed, at(2, 8, 4, 0))], 'Alpha [t] SubtotalXYZ End', 'Alphatotal XYZ End', 'Alpha [t] SubtotalXYZ End'],
    ['with typing before and after it', para('XYZ'), at(0, 5, 2, 8), [type(2, 3, 'q'), (x: E) => opDelete(x.ed, at(2, 9, 3, 1)), type(2, 1, 'w')], 'Alpha [t] SwubqtotalYZ End', 'Alpha wqYZ End', 'Alpha [t] SwubqtotalYZ End'],
    ['that is taken back, and typing', para('XYZ'), at(0, 5, 2, 8), [(x: E) => opDelete(x.ed, at(2, 7, 3, 3)), (x: E) => x.ed.undo(), type(2, 3, 'q')], 'Alpha [t] Subqtotal XYZ End', 'Alphaq XYZ End', 'Alpha [t] Subqtotal XYZ End'],
    ['of a paragraph split before', para('XYZ'), at(0, 5, 2, 8), [(x: E) => opEnter(x.ed, at(2, 3)), (x: E) => opDelete(x.ed, at(2, 3, 3, 0)), type(2, 8, 'q')], 'Alpha [t] Subtotalq XYZ End', 'Alphaq XYZ End', 'Alpha [t] Subtotalq XYZ End'],
  ] as const)
    test(`a deletion made again after another's join ${name}`, async () => {
      const r = await room(await bareDocx(para('Alpha') + T + para('Subtotal') + doc + end))
      const [a, b] = r.all
      opDelete(a.ed, mine)
      await r.quiet()
      a.ed.undo()
      await r.quiet()
      for (const step of theirs) {
        step(b)
        await r.quiet()
      }
      await r.alike(joined)
      for (let i = 0; i < 2; i++) {
        a.ed.redo()
        await r.alike(redone)
        a.ed.undo()
        await r.alike(undone)
      }
      r.close()
    })

  test('an undo leaves what another joined to the paragraph, and takes its own text out of it', async () => {
    const r = await room(await bareDocx(para('Alpha') + T + para('Subtotal') + para('XYZ') + end))
    const [a, b] = r.all
    opDelete(a.ed, at(0, 5, 2, 3))
    await r.quiet()
    opDelete(b.ed, at(0, 7, 1, 1))
    await r.alike('AlphatoYZ End')
    for (let i = 0; i < 2; i++) {
      a.ed.undo()
      // (tal is what they took out)
      await r.alike('Alpha [t] SubtoYZ End')
      a.ed.redo()
      await r.alike('AlphatoYZ End')
    }
    r.close()
  })

  // (Alpha empty, and the text of the paragraph the deletion would join to it gone with that)
  test('a deletion made again does not bring text back that another has deleted since', async () => {
    const r = await room(await bareDocx(para('Alpha') + T + para('Subtotal') + para('XYZ') + end))
    const [a, b] = r.all
    opDelete(a.ed, at(0, 0, 3, 3))
    await r.quiet()
    a.ed.undo()
    await r.quiet()
    opDelete(b.ed, at(0, 0, 2, 3))
    await r.quiet()
    b.ed.undo()
    await r.alike('Alpha [t] Subtotal XYZ End')
    a.ed.redo()
    await r.alike(' End')
    b.ed.redo()
    await r.alike(' End')
    a.ed.undo()
    await r.alike('Alpha [t] Subtotal XYZ End')
    r.close()
  })

  // (`Atal`, what A's step left of Alpha, reads like `Alptotal` with something typed in it: it is all B's)
  test('an undo does not take letters out of a paragraph that a deletion made at the same time has joined others to', async () => {
    const r = await room(await bareDocx(para('Alpha') + T + para('Subtotal') + para('total') + para('Al') + end))
    const [a, b] = r.all
    opDelete(a.ed, at(0, 1, 2, 5))
    opDelete(b.ed, at(0, 3, 3, 0))
    await r.alike('Alptotal Al End')
    a.ed.undo()
    await r.alike('Alptotal [t] Subtotal Al End')
    a.ed.redo()
    await r.alike('Alptotal Al End')
    r.close()
  })

  test('both delete one paragraph and both take it back: its text is there once', async () => {
    for (const first of [0, 1]) {
      const r = await room(await bareDocx(para('One') + para('Alpha') + T + para('Two') + end))
      const [a, b] = r.all
      const steps = [() => opDelete(a.ed, at(1, 0, 3, 3)), () => opDelete(b.ed, at(0, 3, 1, 5))]
      steps[first]()
      steps[1 - first]()
      await r.alike('One End')
      b.ed.undo()
      await r.alike('One Alpha End')
      a.ed.undo()
      await r.alike('One Alpha [t] Two End')
      r.close()
    }
  })

  test('the undo of typing before a page break does not bring back what another deleted after it', async () => {
    const r = await room(await bareDocx(cut('One', 'Oo', A) + para('Two') + para('End'), HEADERS))
    const [a, b] = r.all
    opInsert(b.ed, at(0, 3), 'x')
    await r.quiet()
    opDelete(a.ed, at(0, 4, 3, 3))
    await r.agree()
    b.ed.undo()
    await r.agree()
    expect(shows(a).join(' ')).toBe('One §10000 End')
    r.close()
  })

  // (the breaks are those the parser reads, however the file writes them)
  const box = `<w:r><w:pict><v:shape style="width:100pt;height:50pt"><v:textbox><w:txbxContent>${cut('in', 'box')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
  const BR = '<w:br w:type="page"/>'
  test('the same with the page break in single quotes', async () => {
    const r = await room(await bareDocx(cut('One', 'Oo', A).replace(BR, "<w:br w:type='page'/>") + para('Two') + para('End'), HEADERS))
    const [a, b] = r.all
    opInsert(b.ed, at(0, 3), 'x')
    await r.quiet()
    opDelete(a.ed, at(0, 4, 3, 3))
    await r.agree()
    b.ed.undo()
    await r.agree()
    expect(shows(a).join(' ')).toBe('One §10000 End')
    r.close()
  })
  for (const [name, br, more] of [
    ['in double quotes', BR, ''],
    ['in single quotes', "<w:br w:type='page'/>", ''],
    ['with spaces', '<w:br  w:type = "page" />', ''],
    ['with a character reference', '<w:br w:type="p&#97;ge"/>', ''],
    ['of another prefix', `<q:br xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main" q:type='page'/>`, ''],
    ['next to a text box with one', BR, box],
    ['next to text that reads like one', BR, '<w:r><w:t>type="page"</w:t></w:r>'],
  ] as const)
    for (const cell of [false, true])
      test(`a paragraph of ${cell ? 'a cell' : 'the body'} cut by a page break ${name}, with all its parts and without the last`, async () => {
        const p = cut('One', 'Oo').replace('</w:p>', `${more}</w:p>`).replace(BR, br)
        const src = await bareDocx((cell ? table([['x']]).replace(para('x'), p) : p) + para('End'))
        for (const parts of [2, 1]) {
          const x = await load(src)
          const [first] = x.st.blocks
          const all = (first.t === 'tbl' ? first.rows[0].cells[0].blocks : x.st.blocks).filter((b): b is Paragraph => b.t === 'p' && runsText(b.runs as RRun[]) !== 'End')
          expect(all.length).toBe(2)
          await x.client.direct('docx.edit', { anchor: all[0].pid!, list: [paraSpec(all.slice(0, parts))] })
          const xml = await body(await x.client.call('save'))
          expect([parts, xml.includes(p), xml.includes('<w:t>Oo</w:t>')]).toEqual([parts, parts === 2, parts === 2])
          x.client.destroy()
        }
      })

  test('another types the deleted text between undo and redo: theirs stays', async () => {
    const r = await room(await bareDocx(three, HEADERS))
    const [a, b] = r.all
    overBreak(a)
    a.ed.undo()
    await r.quiet()
    opInsert(b.ed, at(2, 0), 'Two')
    await r.agree()
    for (const [k, want] of [['redo', 'Owo §10000 Two §11000 Three'], ['undo', 'One §10000 TwoTwo §11000 Three'], ['redo', 'Owo §10000 Two §11000 Three']] as const) {
      a.ed[k]()
      await r.agree()
      expect(shows(a).join(' ')).toBe(want)
    }
    r.close()
  })

  test('both delete the same and both take it back: the text is there once, and a redo leaves what the other typed since', async () => {
    for (const range of [at(0, 1, 2, 1), at(0, 2, 2, 2)]) {
      const r = await room(await bareDocx(three, HEADERS))
      const [a, b] = r.all
      overBreak(a)
      opDelete(b.ed, range)
      await r.agree()
      b.ed.undo()
      await r.agree()
      expect(shows(a).join(' ')).toBe('One §10000 Two §11000 Three')
      opInsert(b.ed, at(2, 3), 'x')
      await r.agree()
      for (const k of ['undo', 'redo', 'undo'] as const) {
        a.ed[k]()
        await r.agree()
        expect(shows(a).join(' ')).toBe('One §10000 Twox §11000 Three')
      }
      r.close()
    }
  })

  test('an undo that finds a table of another between its paragraphs changes nothing, and does its work once the table is gone', async () => {
    const r = await room(await bareDocx(three, HEADERS))
    const [a, b] = r.all
    overBreak(a)
    await r.quiet()
    ;(b.ed.input as { sel: () => Sel | null }).sel = () => at(0, 3)
    b.ed.insertTable(1, 1)
    await r.agree()
    const held = shows(a)
    a.ed.undo()
    await r.agree()
    expect(shows(a)).toEqual(held)
    a.ed.redo()
    await r.agree()
    expect(shows(a)).toEqual(held)
    b.ed.undo()
    await r.agree()
    a.ed.undo()
    await r.agree()
    expect(shows(a).join(' ')).toBe('One §10000 Two §11000 Three')
    r.close()
  })

  test('a deletion made again after another typed in what it takes: no text that was not deleted is lost', async () => {
    for (const [i, o] of [[0, 2], [2, 1]]) {
      const r = await room(await bareDocx(three, HEADERS))
      const [a, b] = r.all
      opDelete(a.ed, at(0, 1, 2, 1))
      a.ed.undo()
      await r.quiet()
      opInsert(b.ed, at(i, o), 'x')
      await r.quiet()
      a.ed.redo()
      await r.agree()
      expect(shows(a).join(' ')).toMatch(/^O.*wo.*Three$/)
      expect(shows(a).join(' ')).toContain('x')
      a.ed.undo()
      await r.agree()
      expect(shows(a).join(' ')).toBe(i ? 'One §10000 Txwo §11000 Three' : 'Onxe §10000 Two §11000 Three')
      r.close()
    }
  })

  test('a table pasted at the start of what follows a page break: the page break stays before it, the section break after it', async () => {
    const r = await room(await bareDocx(para('Start') + cut('One', 'Oo', A) + para('Two'), HEADERS))
    const [a] = r.all
    paste(a, at(2, 0), '<table><tr><td>T</td></tr></table>')
    await Bun.sleep(5)
    await r.agree()
    expect(shows(a)).toEqual(['Start', 'One', '^', '[T]', 'Oo', '§10000', 'Two'])
    opInsert(a.ed, at(1, 0), 'x')
    await r.agree()
    a.ed.undo()
    a.ed.undo()
    await r.agree()
    expect(shows(a)).toEqual(['Start', 'One', '^Oo', '§10000', 'Two'])
    r.close()
  })

  test('one puts a table after the paragraph that ends a section while the other splits it', async () => {
    for (const first of [0, 1]) {
      const r = await room(await doc())
      ;(r.all[0].ed.input as { sel: () => Sel | null }).sel = () => at(1, 3)
      const both = [() => r.all[0].ed.insertTable(1, 1), () => opEnter(r.all[1].ed, at(1, 1))]
      both[first]()
      both[1 - first]()
      await r.agree()
      r.close()
    }
  })

  test('one joins two paragraphs while the other puts a table between them: the break is not lost', async () => {
    for (const first of [0, 1]) {
      const r = await room(await doc())
      ;(r.all[1].ed.input as { sel: () => Sel | null }).sel = () => at(0, 3)
      const both = [() => opBackspace(r.all[0].ed, at(1, 0)), () => r.all[1].ed.insertTable(1, 1)]
      both[first]()
      both[1 - first]()
      await r.quiet()
      expect(shows(r.all[1])).toEqual(shows(r.all[0]))
      const files = await Promise.all(r.all.map(async (x) => body(await x.client.call('save'))))
      expect(files[1]).toBe(files[0])
      expect(sects(files[0]).slice(0, 2)).toEqual([A, B])
      // (a join undone, or one more paragraph: the break is where it is shown again)
      r.all[0].ed.undo()
      await r.quiet()
      const xml = await body(await r.all[0].client.call('save'))
      expect(sects(xml).slice(0, 2)).toEqual([A, B])
      expect(sects(xml).length).toBe(3)
      r.close()
    }
  })

  test('a table right after a break, deleted and brought back, stands where it stood for the other', async () => {
    const r = await room(await bareDocx(para('One', A) + table([['a']]) + para('Two')))
    const [a] = r.all
    ;(a.ed.input as { sel: () => Sel | null }).sel = () => at('2.0.0.0', 0)
    a.ed.tableOp('delTable')
    await r.quiet()
    a.ed.undo()
    await r.agree()
    expect(shows(a)).toEqual(['One', '§10000', '[a]', 'Two'])
    r.close()
  })
})

describe('a section break from a peer', () => {
  test('one that names no section of the file is not written, and nothing else is', async () => {
    for (const from of [1, 999, -1, 1.5, NaN, '2', {}, [2], '__proto__']) {
      const x = await load(await doc())
      const i = x.st.blocks.findIndex((b) => b.t === 'sect')
      x.st.blocks[i] = { ...x.st.blocks[i], from } as unknown as Block
      opInsert(x.ed, at(1, 3), '!')
      await settle(x)
      const xml = await body(await x.client.call('save'))
      expect(xml).toContain('Two')
      expect(sects(xml).length).toBe(2)
      x.client.destroy()
    }
  })

  test('one of an older client, which says no section, is that of the paragraph before it', async () => {
    const x = await load(await doc())
    const i = x.st.blocks.findIndex((b) => b.t === 'sect')
    x.st.blocks[i] = { ...x.st.blocks[i], from: undefined } as unknown as Block
    opInsert(x.ed, at(1, 3), '!')
    await same(x)
    x.client.destroy()
  })
})

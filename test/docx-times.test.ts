/**
 * The times of comments and tracked changes (#765). Word writes the time of its user's clock in `w:date`, with a `Z` it
 * does not mean, and the moment in an attribute of its own (`w16du:dateUtc`, `w16cex:dateUtc`), which older files lack.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { momentOf, threadsOf, timeText, wallTime, type DocComment } from '../src/core/comments'
import { blankPptx } from '../src/core/convert'
import { paraSpec } from '../src/core/docx/spec'
import type { Paragraph, TrackMark } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { rebuildZip } from '../src/core/zipwrite'
import { CommentsCtl } from '../src/react/comments/Comments'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { wordDocx } from './comments-builder'
import { bareDocx, para } from './docx-builder'
import { odtFile } from './odt-builder'

const HANOI = 'Asia/Ho_Chi_Minh'
const NEW_YORK = 'America/New_York'
const ZONES = [HANOI, 'UTC', NEW_YORK]
const own = process.env.TZ
/** the clock of this computer is in `zone` from here on */
const inZone = (zone: string | undefined) => {
  if (zone === undefined) delete process.env.TZ
  else process.env.TZ = zone
}
const real = Date.now
const RealDate = Date
/** the time is `iso` */
const itIs = (iso: string) => {
  const t = real.call(Date) - RealDate.parse(iso)
  globalThis.Date = class extends RealDate {
    constructor(...a: unknown[]) {
      super(...((a.length ? a : [RealDate.now() - t]) as unknown as [number]))
    }
    static override now() {
      return RealDate.now() - t
    }
  } as DateConstructor
}
afterEach(() => {
  globalThis.Date = RealDate
  inZone(own)
})

const W16DU = 'http://schemas.microsoft.com/office/word/2023/wordml/word16du'
const at = (pa: string, o: number): Sel => ({ a: { pa, o }, f: { pa, o } })
const part = async (b: Blob, name: string) => (await ZipArchive.open(new BlobSource(b))).text(name)
const said = (iso: string) => timeText(iso, 'en-US')?.replace(/\s/g, ' ')

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  const settle = () => Bun.sleep(30)
  const save = async () => (await settle(), (await client.call('save')) as Blob)
  return { client, st, ed, save, settle }
}
const marks = (st: DocState) => (st.blocks as Paragraph[]).flatMap((p) => p.runs.flatMap((r) => (r.t === 'text' && r.tc ? [r.tc] : [])))
const seen = (tc: TrackMark) => said(momentOf(tc.date, tc.utc))

/** `src` with commentsExtensible.xml: the time in UTC of the comments named */
async function withUtc(src: Blob, utc: Record<string, string>) {
  const zip = await ZipArchive.open(new BlobSource(src))
  const files = new Map<string, string>([
    ['word/commentsExtensible.xml', `<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex">${Object.entries(utc).map(([id, t]) => `<w16cex:commentExtensible w16cex:durableId="${id}" w16cex:dateUtc="${t}"/>`).join('')}</w16cex:commentsExtensible>`],
    ['word/_rels/document.xml.rels', (await zip.text('word/_rels/document.xml.rels')).replace('</Relationships>', '<Relationship Id="rId12" Type="http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible" Target="commentsExtensible.xml"/></Relationships>')],
    ['[Content_Types].xml', (await zip.text('[Content_Types].xml')).replace('</Types>', '<Override PartName="/word/commentsExtensible.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml"/></Types>')],
  ])
  return rebuildZip(zip, files, src.type)
}

describe('a time of a DOCX file', () => {
  for (const [name, date, utc, want] of [
    ['a clock that means no zone by its Z', '2026-12-24T09:15:00Z', undefined, '2026-12-24T09:15:00'],
    ['the same without the Z', '2026-12-24T09:15:00', undefined, '2026-12-24T09:15:00'],
    ['with a fraction', '2026-12-24T09:15:00.5Z', undefined, '2026-12-24T09:15:00.5'],
    ['the moment is known', '2026-12-24T09:15:00Z', '2026-12-24T02:15:00Z', '2026-12-24T02:15:00Z'],
    ['the moment, its Z left out: it is in UTC by definition', '2026-12-24T09:15:00Z', '2026-12-24T02:15:00', '2026-12-24T02:15:00Z'],
    ['a moment that is no time', '2026-12-24T09:15:00Z', 'soon', '2026-12-24T09:15:00'],
    ['an offset, which is meant', '2026-12-24T09:15:00+07:00', undefined, '2026-12-24T02:15:00Z'],
    ['a day alone', '2026-12-24', undefined, '2026-12-24T00:00:00'],
    ['no such day', '2026-02-30T09:15:00Z', undefined, ''],
    ['none', undefined, undefined, ''],
  ] as const)
    test(name, () => expect(momentOf(date, utc)).toBe(want))

  test('what a clock said is shown as it stands, in every zone; a moment as it is there', () => {
    for (const zone of ZONES) {
      inZone(zone)
      expect(said('2026-12-24T09:15:00')).toBe('12/24/2026, 9:15:00 AM')
      // (New York has no 02:30 on that day)
      expect(said('2026-03-08T02:30:00')).toBe('3/8/2026, 2:30:00 AM')
    }
    inZone(HANOI)
    expect(said('2026-12-24T02:15:00Z')).toBe('12/24/2026, 9:15:00 AM')
    expect(said('')).toBeUndefined()
    expect(said('soon')).toBeUndefined()
  })

  test('the clock of a zone, also where it is not whole hours from UTC', () => {
    expect(wallTime(Date.parse('2026-12-24T18:30:29.900Z'), 7 * 60)).toBe('2026-12-25T01:30:29Z')
    expect(wallTime(Date.parse('2026-12-24T18:30:29Z'), -210)).toBe('2026-12-24T15:00:29Z')
  })
})

describe('tracked changes', () => {
  const ins = (date: string, more = '') => `<w:p><w:r><w:t>Text</w:t></w:r><w:ins w:id="5" w:author="Alice" w:date="${date}"${more}><w:r><w:t> more</w:t></w:r></w:ins></w:p>`

  for (const zone of ZONES)
    test(`Word's are shown at the time they were made, on a computer in ${zone}`, async () => {
      inZone(zone)
      const old = await load(await bareDocx(ins('2026-12-24T09:15:00Z')))
      expect(marks(old.st).map(seen)).toEqual(['12/24/2026, 9:15:00 AM'])
      const now = await load(await bareDocx(ins('2026-12-24T09:15:00Z', ` xmlns:w16du="${W16DU}" w16du:dateUtc="2026-12-24T02:15:00Z"`)))
      expect(marks(now.st).map((tc) => momentOf(tc.date, tc.utc))).toEqual(['2026-12-24T02:15:00Z'])
    })

  test('one made here has the time of this clock and the moment, in a namespace that is declared and may be ignored', async () => {
    inZone(HANOI)
    itIs('2026-12-24T18:30:29.400Z')
    const d = await load(await bareDocx(para('Alpha') + para('Beta')))
    d.ed.author = () => 'Vy'
    d.ed.setTracking(true)
    opInsert(d.ed, at('0', 5), '!')
    opBackspace(d.ed, at('1', 4))
    opEnter(d.ed, at('0', 2))
    const xml = await part(await d.save(), 'word/document.xml')
    const time = 'w:author="Vy" w:date="2026-12-25T01:30:29Z" w16du:dateUtc="2026-12-24T18:30:29Z"'
    for (const [tag, n] of [['ins', 2], ['del', 1]] as const) expect(xml.match(new RegExp(`<w:${tag} w:id="\\d+" ${time}/?>`, 'g'))?.length).toBe(n)
    const root = /<w:document\b[^>]*>/.exec(xml)![0]
    expect(root).toContain(` xmlns:w16du="${W16DU}"`)
    expect(root).toMatch(/ mc:Ignorable="(?:[^"]* )?w16du"/)
    expect(root).toContain(' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"')
    // read again, elsewhere: the same moment
    inZone(NEW_YORK)
    const again = await load(await d.save())
    expect(marks(again.st).map(seen)).toEqual(['12/24/2026, 1:30:29 PM', '12/24/2026, 1:30:29 PM'])
    // all taken back: the file as it was
    d.ed.review(false, true)
    expect(await part(await d.save(), 'word/document.xml')).not.toContain('w16du')
  })

  test('the namespace is added to those the file has, however they are written', async () => {
    const src = await bareDocx(para('Alpha'))
    const zip = await ZipArchive.open(new BlobSource(src))
    const doc = await zip.text('word/document.xml')
    const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
    for (const [has, want] of [
      [` xmlns:mc="${mc}" xmlns:w14="u:14" mc:Ignorable="w14"`, ' mc:Ignorable="w14 w16du"'],
      [` xmlns:mc='${mc}' xmlns:w14='u:14' mc:Ignorable='w14'`, ' mc:Ignorable="w14 w16du"'],
      [` xmlns:mc="${mc}" xmlns:w16du="${W16DU}" mc:Ignorable="w16du"`, ' mc:Ignorable="w16du"'],
    ]) {
      const d = await load(await rebuildZip(zip, new Map([['word/document.xml', doc.replace(/(<w:document\b[^>]*)>/, `$1${has}>`)]]), src.type))
      d.ed.setTracking(true)
      opInsert(d.ed, at('0', 5), '!')
      const root = /<w:document\b[^>]*>/.exec(await part(await d.save(), 'word/document.xml'))![0]
      expect(root).toContain(want)
      for (const name of ['xmlns:mc', 'xmlns:w16du', 'Ignorable']) expect(root.split(`${name}=`).length).toBe(2)
    }
  })

  test("a file's keeps both of its times when its paragraph is edited, split and joined", async () => {
    inZone(NEW_YORK)
    const word = 'w:author="Alice" w:date="2026-12-24T09:15:00Z"(?: xmlns:w16du="[^"]*")? w16du:dateUtc="2026-12-24T02:15:00Z"'
    const d = await load(await bareDocx(ins('2026-12-24T09:15:00Z', ` xmlns:w16du="${W16DU}" w16du:dateUtc="2026-12-24T02:15:00Z"`)))
    opInsert(d.ed, at('0', 2), '-')
    opEnter(d.ed, at('0', 8))
    const xml = await part(await d.save(), 'word/document.xml')
    // (the elements of its text: before the new paragraph mark, and after)
    expect(xml.match(/w:author="Alice"/g)?.length).toBeGreaterThan(1)
    expect(xml.match(new RegExp(word, 'g'))).toHaveLength(xml.match(/w:author="Alice"/g)!.length)
  })

  test('an edit made by a version that did not read the moment leaves it in the file', async () => {
    const d = await load(await bareDocx(ins('2026-12-24T09:15:00Z', ` xmlns:w16du="${W16DU}" w16du:dateUtc="2026-12-24T02:15:00Z"`)))
    const [p] = d.st.blocks as Paragraph[]
    const runs = p.runs.map((r) => (r.t === 'text' ? { ...r, text: `${r.text}!`, ...(r.tc ? { tc: { ...r.tc, utc: undefined } } : {}) } : r))
    await d.client.call('docx.edit', { anchor: p.pid!, list: [paraSpec([{ ...p, runs, edited: true }])] })
    expect((await part(await d.save(), 'word/document.xml')).match(/<w:ins\b[^>]*>/g)).toEqual([expect.stringContaining('w16du:dateUtc="2026-12-24T02:15:00Z"')])
  })

  test('so does one of a paragraph whose mark is a change, also where the paragraph was split', async () => {
    const mark = (tag: string, h: string) => `<w:${tag} w:id="${h}" w:author="Alice" w:date="2026-12-24T${h}:15:00Z" xmlns:w16du="${W16DU}" w16du:dateUtc="2026-12-24T0${Number(h) - 7}:15:00Z"/>`
    const d = await load(await bareDocx(para('Text', `<w:rPr>${mark('ins', '09')}${mark('del', '10')}</w:rPr>`) + para('End')))
    const [p] = d.st.blocks as Paragraph[]
    const old = ({ utc: _, ins, ...tc }: TrackMark): TrackMark => ({ ...tc, ...(ins ? { ins: old(ins) } : {}) })
    const half = (pid: number, text: string, end?: TrackMark) => paraSpec([{ ...p, pid, from: p.pid, runs: [{ t: 'text', text, s: {} }], end, edited: true }])
    for (const list of [[half(p.pid!, 'Text!', old(p.end!))], [half(p.pid!, 'Te'), half(1000, 'xt', old(p.end!))]]) {
      await d.client.call('docx.edit', { anchor: p.pid!, list })
      expect((await part(await d.save(), 'word/document.xml')).match(/w16du:dateUtc="[^"]*"/g)).toEqual(['w16du:dateUtc="2026-12-24T02:15:00Z"', 'w16du:dateUtc="2026-12-24T03:15:00Z"'])
    }
  })

  test('an old one gets no moment it does not have', async () => {
    const d = await load(await bareDocx(ins('2026-12-24T09:15:00Z')))
    opEnter(d.ed, at('0', 6))
    const xml = await part(await d.save(), 'word/document.xml')
    expect(xml.match(/w:date="2026-12-24T09:15:00Z"/g)).toHaveLength(2)
    expect(xml).not.toContain('dateUtc')
  })

  test('the hour the clock goes through twice: two changes at one time of it stay two', async () => {
    inZone(NEW_YORK)
    const d = await load(await bareDocx(para('Alpha')))
    d.ed.setTracking(true)
    for (const [o, name, iso] of [[5, 'A', '2026-11-01T05:30:00Z'], [6, 'B', '2026-11-01T06:30:00Z']] as const) {
      d.ed.author = () => name
      itIs(iso)
      opInsert(d.ed, at('0', o), '!')
    }
    const xml = await part(await d.save(), 'word/document.xml')
    expect(xml.match(/w:date="[^"]*" w16du:dateUtc="[^"]*"/g)).toEqual(['w:date="2026-11-01T01:30:00Z" w16du:dateUtc="2026-11-01T05:30:00Z"', 'w:date="2026-11-01T01:30:00Z" w16du:dateUtc="2026-11-01T06:30:00Z"'])
  })
})

describe('comments', () => {
  const A = '1A2B3C01'
  const B = '1A2B3C02'
  const reply = (id: string, time: string, more: Partial<DocComment> = {}): DocComment => ({ id, parent: A, author: { name: 'Vy' }, time, text: id, ...more })

  test('the moment is read where the file has it, else what the clock said', async () => {
    const list = await (await load(await withUtc(await wordDocx(), { [A]: '2026-11-01T03:00:00Z' }))).client.call('comments.list')
    expect(list.map((c) => c.time)).toEqual(['2026-11-01T03:00:00Z', '2026-11-01T10:01:00', '2026-11-01T10:02:00', '2026-11-01T10:03:00'])
  })

  test('a new one has both; those of the file stay as they are, and get no moment the file does not say', async () => {
    const src = await withUtc(await wordDocx(), { [A]: '2026-11-01T03:00:00Z' })
    const d = await load(src)
    const list = await d.client.call('comments.list')
    await d.client.call('comments.set', '0000BEEF', reply('0000BEEF', '2026-12-24T18:30:29Z', { zone: 420 }))
    // (its text is new, its time is not)
    await d.client.call('comments.set', B, { ...list.find((c) => c.id === B)!, text: 'No' })
    const out = await d.save()
    const [was, now] = [await part(src, 'word/comments.xml'), await part(out, 'word/comments.xml')]
    const one = (xml: string, id: number) => new RegExp(`<w:comment w:id="${id}".*?</w:comment>`).exec(xml)![0]
    for (const id of [0, 2, 3]) expect(one(now, id)).toBe(one(was, id))
    expect(one(now, 1)).toContain(' w:date="2026-11-01T10:01:00Z"')
    expect(one(now, 4)).toContain(' w:date="2026-12-25T01:30:29Z"')
    expect((await part(out, 'word/commentsExtensible.xml')).match(/w16cex:durableId="[^>]*"/g)).toEqual([`w16cex:durableId="${A}" w16cex:dateUtc="2026-11-01T03:00:00Z"`, 'w16cex:durableId="0000BEEF" w16cex:dateUtc="2026-12-24T18:30:29Z"'])
    expect((await (await load(out)).client.call('comments.list')).find((c) => c.id === '0000BEEF')?.time).toBe('2026-12-24T18:30:29Z')
  })

  test('one with a time of a host: its zone is that of the time; no zone is what a clock said; no time is none', async () => {
    const d = await load(await wordDocx())
    for (const [id, time] of [['00000001', '2026-12-24T22:00:29+07:00'], ['00000002', '2026-12-24T15:00:29Z'], ['00000003', '2026-12-24T22:00:29'], ['00000004', 'yesterday']]) await d.client.call('comments.set', id, reply(id, time))
    const out = await d.save()
    const xml = await part(out, 'word/comments.xml')
    const dates = Object.fromEntries(xml.split('<w:comment ').filter((c) => /w:author="Vy"/.test(c)).map((c) => [/<w:t [^>]*>(\d+)</.exec(c)![1], / w:date="([^"]*)"/.exec(c)?.[1]]))
    expect(dates).toEqual({ '00000001': '2026-12-24T22:00:29Z', '00000002': '2026-12-24T15:00:29Z', '00000003': '2026-12-24T22:00:29Z', '00000004': undefined })
    expect((await part(out, 'word/commentsExtensible.xml')).match(/dateUtc="[^"]*"/g)).toEqual(['dateUtc="2026-12-24T15:00:29Z"', 'dateUtc="2026-12-24T15:00:29Z"'])
  })

  test("a time of Word's as an older version took it (a room's history, a host that kept it) is no moment; another one is", async () => {
    const d = await load(await withUtc(await wordDocx(), { [A]: '2026-11-01T03:00:00Z' }))
    const list = await d.client.call('comments.list')
    const set = (id: string, time: string) => d.client.call('comments.set', id, { ...list.find((c) => c.id === id)!, time, text: 'Said' })
    const times = async () => Object.fromEntries((await d.client.call('comments.list')).map((c) => [c.id, c.time]))
    await set(B, '2026-11-01T10:01:00Z')
    await set('1A2B3C03', '2026-11-01T10:02:01Z')
    // (the file has the moment of this one: an older version took that)
    await set(A, '2026-11-01T10:00:00Z')
    expect(await times()).toMatchObject({ [A]: '2026-11-01T10:00:00Z', [B]: '2026-11-01T10:01:00', '1A2B3C03': '2026-11-01T10:02:01Z' })
    const out = await d.save()
    expect(await part(out, 'word/commentsExtensible.xml')).not.toContain(B)
    expect(await part(out, 'word/comments.xml')).toMatch(/<w:comment w:id="1" [^>]*w:date="2026-11-01T10:01:00Z"/)
  })

  test('replies of both kinds: a view lists them by when they were made, a file those it had first', async () => {
    // Bob answered at 10:01 by his clock; Vy, in Hanoi as he was, half an hour later: 03:31 UTC
    const late = reply('0000BEEF', '2026-11-01T03:31:00Z', { zone: 420 })
    const d = await load(await wordDocx())
    await d.client.call('comments.set', late.id, late)
    const order = (list: DocComment[]) => threadsOf(list)[0].replies.map((r) => r.id)
    inZone(HANOI)
    expect(order(await d.client.call('comments.list'))).toEqual([B, late.id])
    const files = []
    for (const zone of ZONES) {
      inZone(zone)
      files.push(await part(await d.save(), 'word/commentsExtended.xml'))
    }
    expect(new Set(files).size).toBe(1)
    const ids = [...(await part(await d.save(), 'word/commentsIds.xml')).matchAll(/durableId="([^"]*)"/g)].map((m) => m[1])
    expect(ids.slice(0, 3)).toEqual([A, B, late.id])
  })

  test('the panel says the zone of its clock, for a document only', async () => {
    inZone(NEW_YORK)
    itIs('2026-12-24T18:30:29Z')
    for (const [kind, zone] of [['docx', -300], ['xlsx', undefined], ['pptx', undefined]] as const) {
      const made: DocComment[] = []
      const root: DocComment = { id: A, author: { name: 'Ann' }, time: '2026-11-01T10:00:00', text: 'Hm' }
      const client = { call: async (m: string, _id?: string, c?: DocComment) => (m === 'comments.list' ? [root] : void made.push(c!)), on: () => () => {} } as unknown as DocumentClient
      const ctl = new CommentsCtl(client)
      ctl.attach()
      ctl.setHost({ kind, hint: () => '', pending: () => null, placed: () => [], reveal: () => {} })
      ctl.canComment = true
      await Bun.sleep(5)
      await ctl.reply(A, 'Yes', [])
      expect(made.map((c) => [c.time, c.zone])).toEqual([['2026-12-24T18:30:29Z', zone]])
    }
  })
})

describe('a room with copies in two time zones', () => {
  test('a change and a comment made in each are the same moment, and the same bytes, in both', async () => {
    const src = await wordDocx()
    const hub = new CollabHub()
    const join = async (name: string) => {
      const x = await load(src)
      registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
      x.ed.author = () => name
      x.ed.setTracking(true)
      return { ...x, name, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 1), room: 'd', user: { name }, base: 0 }) }
    }
    const cs = [await join('Vy'), await join('Eve')]
    const quiet = async () => {
      for (let i = 0; i < 500; i++) {
        await Bun.sleep(3)
        await Promise.all(cs.map((c) => c.collab.session.idle()))
        if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    await quiet()
    const zones = [HANOI, NEW_YORK]
    for (const [k, c] of cs.entries()) {
      inZone(zones[k])
      itIs(`2026-12-24T18:3${k}:00Z`)
      opInsert(c.ed, at('2', k * 7), c.name)
      const id = `0000BEE${k}`
      await c.client.call('comments.set', id, { id, parent: '1A2B3C01', author: { name: c.name }, time: `2026-12-24T18:3${k}:30Z`, zone: -new Date().getTimezoneOffset(), text: 'Yes' })
      await quiet()
    }
    const saved = []
    for (const [k, c] of cs.entries()) {
      inZone(zones[k])
      saved.push(await c.save())
    }
    // (each part: the archive says when it was saved)
    const parts = await Promise.all(
      saved.map(async (b) => {
        const zip = await ZipArchive.open(new BlobSource(b))
        return Object.fromEntries(await Promise.all(zip.list().map(async (e) => [e.name, await zip.text(e.name)])))
      }),
    )
    expect(parts[0]).toEqual(parts[1])
    expect(await cs[0].client.direct('collab.digest')).toBe(await cs[1].client.direct('collab.digest'))
    const xml = await part(saved[0], 'word/document.xml')
    expect([...xml.matchAll(/w:author="(\w+)" w:date="([^"]*)" w16du:dateUtc="([^"]*)"/g)].map((m) => m.slice(1)).sort()).toEqual([
      ['Eve', '2026-12-24T13:31:00Z', '2026-12-24T18:31:00Z'],
      ['Vy', '2026-12-25T01:30:00Z', '2026-12-24T18:30:00Z'],
    ])
    const dates = [...(await part(saved[0], 'word/comments.xml')).matchAll(/w:author="(Vy|Eve)" w:date="([^"]*)"/g)].map((m) => m[2])
    expect(dates).toEqual(['2026-12-25T01:30:30Z', '2026-12-24T13:31:30Z'])
    for (const c of cs) c.collab.close()
  })
})

describe('other formats', () => {
  test('an OpenDocument file has the time of its author, and gets that of a new comment', async () => {
    const note = '<text:p>a<office:annotation><dc:creator>Bob</dc:creator><dc:date>2026-12-24T09:15:00.123456789</dc:date><text:p>Old</text:p></office:annotation>b</text:p>'
    const client = await DocumentClient.open(await odtFile({ body: note }), { worker: false, nativeOdf: true })
    await client.call('docx.start')
    const [c] = await client.call('comments.list')
    expect(c.time).toBe('2026-12-24T09:15:00')
    await client.call('comments.set', c.id, { ...c, text: 'Changed' })
    expect(await part((await client.call('save')) as Blob, 'content.xml')).toContain('<dc:date>2026-12-24T09:15:00</dc:date>')
    await client.call('comments.set', c.id, { ...c, text: 'Changed', time: '2026-12-24T18:30:29Z', zone: 420 })
    expect(await part((await client.call('save')) as Blob, 'content.xml')).toContain('<dc:date>2026-12-25T01:30:29</dc:date>')
  })

  test('a classic comment of a presentation: the time of its author, with how far that is from UTC', async () => {
    const P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const zip = await ZipArchive.open(new BlobSource(await blankPptx()))
    const rels = 'ppt/slides/_rels/slide1.xml.rels'
    const bias = (v: string) => `<p:extLst><p:ext uri="{C676402C-5697-4E1C-873F-D02D1690AC5C}"><p15:threadingInfo xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main" timeZoneBias="${v}"/></p:ext></p:extLst>`
    const cm = (i: number, more: string) => `<p:cm authorId="1" dt="2026-12-24T22:00:29.123" idx="${i}"><p:pos x="10" y="${i * 100}"/><p:text>${i}</p:text>${more}</p:cm>`
    const src = await rebuildZip(
      zip,
      new Map([
        [rels, (await zip.text(rels)).replace('</Relationships>', `<Relationship Id="rId9" Type="${R}/comments" Target="../comments/comment1.xml"/></Relationships>`)],
        ['ppt/comments/comment1.xml', `<p:cmLst xmlns:p="${P}">${cm(1, bias('-420'))}${cm(2, bias('300'))}${cm(3, '')}${cm(4, bias('x'))}</p:cmLst>`],
        ['[Content_Types].xml', (await zip.text('[Content_Types].xml')).replace('</Types>', '<Override PartName="/ppt/comments/comment1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.comments+xml"/></Types>')],
      ]),
      'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    )
    const times = async (b: Blob) => (await (await DocumentClient.open(b, { worker: false })).call('comments.list')).sort((a, b) => Number(a.text) - Number(b.text)).map((c) => c.time)
    const want = ['2026-12-24T15:00:29', '2026-12-25T03:00:29', '2026-12-24T22:00:29', '2026-12-24T22:00:29']
    expect((await times(src)).map((t) => t.slice(0, 19))).toEqual(want)
    const client = await DocumentClient.open(src, { worker: false })
    const [first] = await client.call('comments.list')
    await client.call('comments.set', first.id, { ...first, done: true })
    expect((await times((await client.call('save')) as Blob)).map((t) => t.slice(0, 19))).toEqual(want)
  })
})

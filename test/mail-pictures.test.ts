/** a picture a message shows many times is in its document once (#703) */
import { afterEach, describe, expect, test } from 'bun:test'
import { docxHost, docxWritten } from '../src/collab/docx-host'
import type { Block, Inline } from '../src/core/docx/types'
import { openMail } from '../src/core/mail'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { opDelete, opInsertRuns } from '../src/react/edit/input'
import type { RRun } from '../src/react/edit/rich'
import { b64, latin1, msgFile, png } from './mail-builder'

const clients: DocumentClient[] = []
afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

interface Attached {
  data: Uint8Array | string
  cid?: string
  name?: string
  type?: string
}
/** a message of an HTML body and what it carries */
const message = (html: string, attached: Attached[]) =>
  [
    'From: a@example.org',
    'Subject: Pictures',
    'Content-Type: multipart/related; boundary="r"',
    '',
    '--r',
    'Content-Type: text/html; charset=utf-8',
    '',
    html,
    ...attached.flatMap(({ data, cid, name = 'image001.png', type = 'image/png' }) => [
      '--r',
      `Content-Type: ${type}; name="${name}"`,
      ...(cid ? [`Content-ID: <${cid}>`] : []),
      ...(typeof data === 'string' ? ['', data] : ['Content-Transfer-Encoding: base64', '', b64(data)]),
    ]),
    '--r--',
    '',
  ].join('\r\n')

/** the document made of a message, its parts, and the pictures the reader finds in it */
async function made(source: string | Uint8Array, format: 'eml' | 'msg' = 'eml') {
  const mail = await openMail(typeof source === 'string' ? latin1(source) : source, format)
  return { ...(await parts(mail.docx)), docx: mail.docx, listed: mail.info.attachments.map((a) => a.name) }
}
async function parts(docx: Blob) {
  const zip = await ZipArchive.open(new BlobSource(docx))
  const names = zip.list().map((e) => e.name)
  const media = names.filter((n) => n.startsWith('word/media/'))
  const text = (await Promise.all(names.filter((n) => /\.(xml|rels)$/.test(n)).map((n) => zip.text(n)))).join('\n')
  const ids = [...text.matchAll(/<wp:docPr id="(\d+)"/g)].map((m) => m[1])
  const rels = (await zip.text('word/_rels/document.xml.rels')).match(/\/image"/g)?.length ?? 0
  return { zip, media, text, ids, rels }
}
async function open(docx: Blob) {
  const client = await DocumentClient.open(docx, { worker: false })
  clients.push(client)
  const { editor: ed, st } = await docxHost(client)
  const settle = () => docxWritten({ editor: ed, st })
  const save = async () => (await client.call('save')) as Blob
  return { client, ed, st, settle, save, pictures: () => picturesOf(st.blocks) }
}
type Img = Extract<Inline, { t: 'img' }>
const runsOf = (blocks: Block[]): Inline[] => blocks.flatMap((b) => (b.t === 'p' ? b.runs : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => runsOf(c.blocks))) : []))
const picturesOf = (blocks: Block[]) => runsOf(blocks).filter((r): r is Img => r.t === 'img')
/** a picture whose bytes do not compress: `n` of them after its end */
const large = (n: number) => {
  const out = new Uint8Array(png(12, 8).length + n)
  out.set(png(12, 8))
  for (let i = png(12, 8).length, s = 7; i < out.length; i++) out[i] = (s = (Math.imul(s, 1103515245) + 12345) >>> 0) >>> 24
  return out
}

describe('mail: one picture shown many times (#703)', () => {
  test('one part and one relationship, however often it is shown; each use has its size, words, link and id', async () => {
    const logo = large(200_000)
    const uses =
      '<p><img src="cid:logo@x" width=20 alt="Small"></p><p><img src="CID:LOGO%40X" width="40" height="40" alt="Large"></p>' +
      '<p><a href="https://example.org/a"><img src="cid:logo@x" width=20></a></p><table border=1><tr><td><img src="cid:logo&#64;x"></td><td><img src="logo.png"></td></tr></table>'
    const once = await made(message('<p><img src="cid:logo@x"></p>', [{ data: logo, cid: 'logo@x', name: 'logo.png' }]))
    const m = await made(message(uses + '<p><img src="cid:logo@x" width=20></p>'.repeat(300), [{ data: logo, cid: 'logo@x', name: 'logo.png' }]))
    expect([m.media, m.rels, m.listed]).toEqual([['word/media/image1.png'], 1, []])
    expect(m.docx.size).toBeLessThan(once.docx.size + 20_000)
    expect([m.ids.length, new Set(m.ids).size]).toEqual([305, 305])
    // the bytes are the attachment's own
    expect(await m.zip.bytes('word/media/image1.png')).toEqual(logo)
    const pictures = (await open(m.docx)).pictures()
    expect(pictures.length).toBe(305)
    expect(new Set(pictures.map((p) => p.target))).toEqual(new Set(['word/media/image1.png']))
    expect(pictures.slice(0, 2)).toMatchObject([{ w: 15, h: 10, alt: 'Small' }, { w: 30, h: 30, alt: 'Large' }])
  })

  test('the same picture attached again, as every reply of a thread brings it, or written into the HTML: one part; another of its length is its own', async () => {
    const [logo, other] = [png(12, 8), png(12, 8)]
    other[other.length - 1] ^= 1
    const data = `data:image/png;base64,${b64(logo).replace(/\s/g, '')}`
    const m = await made(
      message(`<p><img src="cid:1"><img src="cid:2"><img src="${data}"><img src="${data}"><img src="cid:3"></p>`, [
        { data: logo, cid: '1' },
        { data: logo, cid: '2', name: 'image002.png' },
        { data: other, cid: '3', name: 'image003.png' },
      ]),
    )
    expect([m.media, m.listed]).toEqual([['word/media/image1.png', 'word/media/image2.png'], []])
    const targets = (await open(m.docx)).pictures().map((p) => p.target.slice(-5, -4))
    expect(targets).toEqual(['1', '1', '1', '1', '2'])
    expect(await m.zip.bytes('word/media/image2.png')).toEqual(other)
  })

  test('messages attached to a message: each finds its own pictures only, equal ones are one part', async () => {
    const logo = { name: 'logo.png', mime: 'image/png', cid: 'logo', data: png(12, 8) }
    const body = '<p><img src="cid:logo"></p>'
    const m = await made(
      msgFile({
        subject: 'Outer',
        html: `${body}<p><img src="cid:inner" alt="not here"></p>`,
        attachments: [
          logo,
          { name: 'One.msg', message: { subject: 'One', html: body, attachments: [logo] } },
          { name: 'Two.msg', message: { subject: 'Two', html: body, attachments: [{ ...logo, data: png(5, 5) }, { ...logo, name: 'inner.png', cid: 'inner' }] } },
          { name: 'Three.msg', message: { subject: 'Three', html: '<p><img src="cid:logo" alt="nor here"></p>', attachments: [] } },
        ],
      }),
      'msg',
    )
    expect(m.media.length).toBe(2)
    expect((await open(m.docx)).pictures().map((p) => p.target.slice(-5, -4))).toEqual(['1', '1', '2'])
    for (const t of ['[not here]', '[nor here]', 'inner.png']) expect(m.text).toContain(t)
  })

  test('an address that names nothing the message carries, or nothing that is a picture, is its words; no address is in the document', async () => {
    const odd = ['cid:none', 'cid:0', 'cid:1', 'cid:%zz', 'cid:', 'cid:text', 'cid:svg', 'cid:cut', 'image1.png', 'rIdM1', 'word/media/image1.png', 'blob:null/1', 'attachment:0', '0', '__proto__', 'constructor']
    const m = await made(
      message(`<p><img src="cid:secret-address"></p>${odd.map((src, i) => `<p><img src="${src}" alt="words ${i}"></p>`).join('')}`, [
        { data: png(12, 8), cid: 'secret-address', name: 'a.png' },
        { data: 'no picture', cid: 'text', name: 'b.png' },
        { data: '<svg xmlns="http://www.w3.org/2000/svg"/>', cid: 'svg', name: 'c.svg', type: 'image/svg+xml' },
        // (a JPEG too short to say its size)
        { data: Uint8Array.of(0xff, 0xd8, 0xff, 0xe0, 0, 4, 0, 0), cid: 'cut', name: 'd.jpg', type: 'image/jpeg' },
      ]),
    )
    expect([m.media, m.ids.length]).toEqual([['word/media/image1.png'], 1])
    odd.forEach((_, i) => expect(m.text).toContain(`[words ${i}]`))
    expect(m.text).not.toMatch(/cid:|secret-address/)
    // those that could not be drawn can be saved
    expect(m.listed).toEqual(['b.png', 'c.svg', 'd.jpg'])
  })

  test('the address of a picture is the one a browser reads: a ">" or "src=" in another attribute, spaces in it', async () => {
    const m = await made(
      message('<p><img alt="a > b" src="cid:a"><img alt="src=x" src=" cid:a "><img data-src="later" src="cid:a"><img src="my logo.png"></p><!-- <img src="cid:b"> -->', [
        { data: png(12, 8), cid: 'a', name: 'my logo.png' },
        { data: png(5, 5), cid: 'b', name: 'b.png' },
      ]),
    )
    expect([m.ids.length, m.media.length, m.listed]).toEqual([4, 1, ['b.png']])
  })

  test('the document made is edited: one use deleted, copied or replaced leaves the others; undone, saved and opened again', async () => {
    const src = (await made(message('<p>A <img src="cid:a" width=20> one</p><p>B <img src="cid:a" width=40> two</p><p>C <img src="cid:a" width=60> three</p>', [{ data: png(12, 8), cid: 'a' }]))).docx
    const d = await open(src)
    const at = (word: string) => {
      const pa = d.st.blocks.findIndex((b) => b.t === 'p' && b.runs.some((r) => r.t === 'text' && r.text.includes(word)))
      return { a: { pa: String(pa), o: 2 }, f: { pa: String(pa), o: 3 } }
    }
    const widths = async () => (await open(await d.save())).pictures().map((p) => Math.round(p.w))
    const saved = async () => parts(await d.save())
    expect(await widths()).toEqual([15, 30, 45])

    opDelete(d.ed, (d.ed.input.lastSel = at('one')))
    await d.settle()
    expect([await widths(), (await saved()).media]).toEqual([[30, 45], ['word/media/image1.png']])

    // a copy of the second, before the third
    const copy = { ...d.pictures()[0] } as RRun
    const to = at('three')
    opInsertRuns(d.ed, { a: to.a, f: to.a }, [[copy]])
    await d.settle()
    const copied = await saved()
    expect([await widths(), copied.media, new Set(copied.ids).size]).toEqual([[30, 30, 45], ['word/media/image1.png'], 3])

    const { rid, path } = await d.client.call('docx.image', png(5, 5).slice().buffer as ArrayBuffer, 'png')
    opInsertRuns(d.ed, (d.ed.input.lastSel = at('two')), [[{ t: 'img', target: path, rid, w: 30, h: 30 } as RRun]])
    await d.settle()
    const replaced = await saved()
    expect(replaced.media.length).toBe(2)
    expect((await open(await d.save())).pictures().map((p) => p.target === 'word/media/image1.png')).toEqual([false, true, true])

    for (let i = 0; i < 3; i++) d.ed.undo()
    await d.settle()
    expect([await widths(), (await saved()).media]).toEqual([[15, 30, 45], ['word/media/image1.png']])
  })
})

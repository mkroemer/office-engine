/** Edits of pictures written as VML (`w:pict`, the preview of a `w:object`) are saved. */
import { describe, expect, test } from 'bun:test'
import { inlineSpec, paraSpec } from '../src/core/docx/spec'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import { OoxmlPack, Part, WML_CT, WML_NS, XML_HEAD } from '../src/core/ooxml'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { registerHost } from '../src/collab/hosts'
import { MemoryTransport } from '../src/collab/transport'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'

// (by value: a test that stood one in may have put back none)
if (!(globalThis as { Image?: unknown }).Image) {
  ;(globalThis as Record<string, unknown>).Image = class {
    naturalWidth = 1
    naturalHeight = 1
    onload?: () => void
    set src(_: string) {
      queueMicrotask(() => this.onload?.())
    }
  }
}
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

const NS = `${WML_NS} xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"`
const STYLE = 'width:72pt;height:36pt;mso-position-horizontal-relative:char'

/** a picture as `w:pict` and the preview of an embedded object, in `rId`s of their part */
const pict = (rid: string) =>
  `<w:r><w:pict><v:shape id="_x0000_i1025" style="${STYLE}"><v:imagedata r:id="${rid}" o:title="old name" cropleft="0.25" croptop="-8192f"/></v:shape></w:pict></w:r>`
const object = (rid: string, ole: string) =>
  `<w:r><w:object w:dxaOrig="1440" w:dyaOrig="720"><v:shape id="_x0000_i1026" style="width:1in;height:0.5in" o:ole=""><v:imagedata r:id="${rid}" o:title=""/></v:shape>` +
  `<o:OLEObject Type="Embed" ProgID="Excel.Sheet.8" ShapeID="_x0000_i1026" DrawAspect="Content" ObjectID="_1" r:id="${ole}"/></w:object></w:r>`
const p = (body: string) => `<w:p>${body}</w:p>`

async function sample(own?: (img: string, img2: string) => string): Promise<Blob> {
  const pack = new OoxmlPack('word/document.xml', `${WML_CT}.document`)
  const doc = new Part('word/document.xml')
  const header = new Part('word/header1.xml')
  const img = doc.rel('image', 'media/image1.png')
  const ole = doc.rel('oleObject', 'embeddings/oleObject1.bin')
  const hImg = header.rel('image', 'media/image1.png')
  const hOle = header.rel('oleObject', 'embeddings/oleObject1.bin')
  const hdr = doc.rel('header', 'header1.xml')
  pack.addMedia('word/media/image1.png', PNG, 'image/png')
  pack.addMedia('word/embeddings/oleObject1.bin', new Uint8Array([1, 2, 3]), 'application/vnd.openxmlformats-officedocument.oleObject')
  pack.add('word/header1.xml', `${XML_HEAD}<w:hdr ${NS}>${p(pict(hImg))}${p(object(hImg, hOle))}</w:hdr>`, `${WML_CT}.header+xml`, header)
  const body = own?.(img, doc.rel('image', 'media/image2.png')) ??
    p(pict(img)) +
    p(object(img, ole)) +
    `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${p(pict(img))}</w:tc><w:tc>${p(object(img, ole))}</w:tc></w:tr></w:tbl>` +
    p('<w:r><w:t>end</w:t></w:r>')
  pack.addMain(doc, `${XML_HEAD}<w:document ${NS}><w:body>${body}<w:sectPr><w:headerReference w:type="default" r:id="${hdr}"/></w:sectPr></w:body></w:document>`)
  return pack.pack()
}

type Img = Extract<Inline, { t: 'img' }>
const paras = (blocks: Block[]): Paragraph[] => blocks.flatMap((b) => (b.t === 'p' ? [b] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => paras(c.blocks))) : []))
const pictures = (blocks: Block[]) => paras(blocks).flatMap((x) => x.runs.filter((r): r is Img => r.t === 'img'))

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  const done = new Promise<void>((r) => client.on('docx:done', () => r()))
  void client.call('docx.start')
  await done
  return { client, st }
}

async function read(saved: Blob) {
  const zip = await ZipArchive.open(new BlobSource(saved))
  const text = async (name: string) => new TextDecoder().decode(await zip.bytes(name))
  return { zip, text, document: await text('word/document.xml'), header: await text('word/header1.xml') }
}

type Op = 'resize' | 'alt' | 'replace'
/** what each operation must have written for the four pictures of the body and the table */
async function check(saved: Blob, original: Blob, op: Op) {
  const out = await read(saved)
  const was = await read(original)
  expect(out.header).toBe(was.header)
  expect(out.document.match(/<o:OLEObject [^>]*>/g)).toEqual(was.document.match(/<o:OLEObject [^>]*>/g))
  expect(out.zip.has('word/embeddings/oleObject1.bin')).toBe(true)
  expect(out.document.match(/w:dxaOrig="1440" w:dyaOrig="720"/g)).toHaveLength(2)
  const shown = pictures((await load(saved)).st.blocks)
  expect(shown).toHaveLength(4)
  if (op === 'resize') {
    // (in the unit each was written in, the rest of the style kept)
    expect(out.document.match(/style="width:100pt;height:90pt;mso-position-horizontal-relative:char"/g)).toHaveLength(2)
    expect(out.document.match(/style="width:1\.3889in;height:1\.25in"/g)).toHaveLength(2)
    for (const x of shown) expect([Math.round(x.w), Math.round(x.h)]).toEqual([100, 90])
    expect(out.document.match(/o:title="old name" cropleft="0\.25"/g)).toHaveLength(2)
  } else if (op === 'alt') {
    expect(out.document.match(/alt="A &quot;chart&quot; &amp; more"/g)).toHaveLength(4)
    for (const x of shown) expect(x.alt).toBe('A "chart" & more')
  } else {
    expect(out.document).not.toContain('old name')
    expect(out.document).not.toContain('crop')
    for (const x of shown) {
      expect(x.target).not.toBe('word/media/image1.png')
      expect(x.crop).toBeUndefined()
      expect(out.zip.has(x.target!)).toBe(true)
    }
  }
}

describe('VML pictures', () => {
  test('are read with their cut, bounded, and their alternative text', async () => {
    const { st } = await load(await sample())
    const [a, b] = pictures(st.blocks)
    expect(a.crop).toEqual([0.25, -0.125, 0, 0])
    expect([a.w, a.h, b.w, b.h]).toEqual([72, 36, 72, 36])
    const wild = await read(await sample())
    const files = new Map<string, Uint8Array>()
    for (const e of wild.zip.list()) files.set(e.name, await wild.zip.bytes(e.name))
    files.set('word/document.xml', new TextEncoder().encode(wild.document.replaceAll('cropleft="0.25" croptop="-8192f"', 'cropleft="1e999" croptop="-50" cropright="junk" cropbottom="9999999f"')))
    const { writeZip } = await import('../src/core/zipwrite')
    // (one that would leave nothing of the picture is no cut: it is shown whole)
    expect(pictures((await load(await writeZip(files))).st.blocks)[0].crop).toBeUndefined()
    files.set('word/document.xml', new TextEncoder().encode(wild.document.replaceAll('cropleft="0.25" croptop="-8192f"', 'cropleft="1e999" croptop="-50" cropright="junk" cropbottom="0.5"')))
    expect(pictures((await load(await writeZip(files))).st.blocks)[0].crop).toEqual([0, -1, 0, 0.5])
  })

  test('an edit changes the picture shown, not the others of the same drawing', async () => {
    const shape = (rid: string) => `<v:shape style="width:2000;height:2000"><v:imagedata r:id="${rid}"/></v:shape>`
    const group = (a: string, b: string) => p(`<w:r><w:pict><v:group style="width:200pt;height:100pt" coordsize="4000,2000">${shape(a)}${shape(b)}</v:group></w:pict></w:r>`)
    const two = (a: string, b: string) => p(`<w:r><w:pict>${shape(a)}${shape(b)}</w:pict></w:r>`)
    for (const [own, edited] of [[two, 1], [group, 0]] as const) {
      const original = await sample(own)
      const { client, st } = await load(original)
      const para = paras(st.blocks).find((x) => x.runs.some((r) => r.t === 'img'))!
      const added = await client.call('docx.image', PNG.map((v, k) => (k === PNG.length - 1 ? v ^ 1 : v)).buffer, 'png')
      const runs = para.runs.map((r): Inline => (r.t === 'img' ? { ...r, w: 100, h: 50, resized: true, alt: 'new', altSet: true, target: added.path, rid: added.rid, repl: true } : r))
      await client.call('docx.edit', { anchor: para.pid!, list: [paraSpec([{ ...para, runs, edited: true }])] })
      const shapes = (xml: string) => xml.match(/<v:shape .*?<\/v:shape>/g)!
      const was = shapes((await read(original)).document)
      const now = shapes((await read(await client.call('save'))).document)
      expect(now).toHaveLength(2)
      expect(now.map((x, k) => x !== was[k])).toEqual([edited === 1, false])
      if (edited) expect(now[0]).toBe(`<v:shape style="width:133.3333;height:66.6667" alt="new"><v:imagedata r:id="${added.rid}"/></v:shape>`)
    }
  })

  for (const op of ['resize', 'alt', 'replace'] as const) {
    test(`${op}: saved for w:pict and w:object, in the body and in a table cell`, async () => {
      const original = await sample()
      const { client, st } = await load(original)
      const added = op === 'replace' ? await client.call('docx.image', PNG.slice(0, PNG.length).map((v, k) => (k === PNG.length - 1 ? v ^ 1 : v)).buffer, 'png') : undefined
      for (const para of paras(st.blocks)) {
        if (!para.runs.some((r) => r.t === 'img')) continue
        const runs = para.runs.map((r): Inline => {
          if (r.t !== 'img') return r
          if (op === 'resize') return { ...r, w: 100, h: 90, resized: true }
          if (op === 'alt') return { ...r, alt: 'A "chart" & more', altSet: true }
          const { crop: _, ...x } = r
          return { ...x, target: added!.path, rid: added!.rid, repl: true, resized: true }
        })
        expect(runs.map(inlineSpec)).toHaveLength(runs.length)
        await client.call('docx.edit', { anchor: para.pid!, list: [paraSpec([{ ...para, runs, edited: true }])] })
      }
      await check(await client.call('save'), original, op)
    })

    test(`${op} in a room: both copies save the same`, async () => {
      const original = await sample()
      const hub = new CollabHub()
      const join = async (name: string) => {
        const { client, st } = await load(original)
        const editor = new DocxEditor(client, st, () => {})
        registerHost(client, 'docx', { editor, st })
        return { client, st, editor, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'd', user: { name } }) }
      }
      const a = await join('a')
      const b = await join('b')
      const settle = async (cs: Collab[]) => {
        for (let i = 0; i < 300; i++) {
          await sleep(10)
          await Promise.all(cs.map((c) => c.session.idle()))
          if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
        }
        throw new Error('did not settle')
      }
      await settle([a.collab, b.collab])
      // (the four pictures: two paragraphs of the body, then the two cells)
      const places = () => {
        const out: { pa: string; o: number }[] = []
        a.st.blocks.forEach((block, i) => {
          if (block.t === 'p' && block.runs.some((r) => r.t === 'img')) out.push({ pa: `${i}`, o: 0 })
          if (block.t === 'tbl') block.rows.forEach((row, r) => row.cells.forEach((_, c) => out.push({ pa: `${i}.${r}.${c}.0`, o: 0 })))
        })
        return out
      }
      for (const at of places()) {
        a.editor.input.lastSel = { a: at, f: { pa: at.pa, o: at.o + 1 } }
        if (op === 'resize') a.editor.setImageSize(100, 90)
        else if (op === 'alt') a.editor.setAltText('A "chart" & more')
        else await a.editor.replaceImage(new Blob([PNG.map((v, k) => (k === PNG.length - 1 ? v ^ 1 : v))], { type: 'image/png' }))
        await settle([a.collab, b.collab])
      }
      const [sa, sb] = await Promise.all([a.client.call('save'), b.client.call('save')])
      const [ra, rb] = await Promise.all([read(sa), read(sb)])
      expect(rb.document).toBe(ra.document)
      await check(sa, original, op)
      await check(sb, original, op)
      a.collab.close()
      b.collab.close()
    })
  }
})

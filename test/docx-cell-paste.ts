/** Rooms in which cells are pasted into the cells of a table: the document, what is pasted, and what all copies must agree on */
import { expect } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { docxHost } from '../src/collab/docx-host'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, Inline } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, item, listParts, para } from './docx-builder'

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
// (a picture's size is read by the browser's Image, which the tests do not have)
if (!('Image' in globalThis)) {
  ;(globalThis as Record<string, unknown>).Image = class {
    naturalWidth = 1
    naturalHeight = 1
    onload?: () => void
    set src(_: string) {
      queueMicrotask(() => this.onload?.())
    }
  }
}

const picture = `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="P"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
const named = '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:bookmarkStart w:id="7" w:name="here"/><w:r><w:t>named</w:t></w:r><w:bookmarkEnd w:id="7"/></w:p>'
const cell = (inside: string, pr = '') => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${pr}</w:tcPr>${inside}</w:tc>`
const row = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`

/**
 * A paragraph, a table of four rows and three columns, a paragraph. In the table: plain cells, one with an item of a
 * list, one over two columns, one over two rows, one of two paragraphs, one with a picture, one with a bookmark and a
 * page break before it, one of nothing.
 */
export const cellDoc = () => {
  const list = listParts('decimal')
  return bareDocx(
    `${para('above')}<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(3)}</w:tblGrid>${[
      row(cell(para('wide')), cell(para('x')), cell(item('listed'))),
      row(cell(para('over two'), '<w:gridSpan w:val="2"/>'), cell(para('tall'), '<w:vMerge w:val="restart"/>')),
      row(cell(para('first') + para('second')), cell(`<w:p><w:r><w:t>pic</w:t></w:r>${picture}</w:p>`), cell(para(''), '<w:vMerge/>')),
      row(cell(named), cell(para('')), cell(para('last'))),
    ].join('')}</w:tbl>${para('below')}`,
    {
      ...list,
      files: { ...list.files, 'word/media/p.png': Uint8Array.from(atob(PNG), (c) => c.charCodeAt(0)) },
      rels: `${list.rels ?? ''}<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/>`,
      types: `${list.types ?? ''}<Default Extension="png" ContentType="image/png"/>`,
    },
  )
}

const td = (inside: string, attrs = '') => `<td${attrs}>${inside}</td>`
const tr = (...cells: string[]) => `<tr>${cells.join('')}</tr>`
/** what is pasted, as another program has it in the clipboard */
export const BLOCKS: Record<string, string> = {
  'two paragraphs beside one': tr(td('<p>e</p><p>f</p>'), td('g')),
  'two cells': tr(td('e'), td('f')),
  'one cell': tr(td('e')),
  'one cell of three paragraphs': tr(td('<p>e</p><p>f</p><p>g</p>')),
  'more columns than there are': tr(...['e', 'f', 'g', 'h'].map((x) => td(x))),
  'more rows than there are': ['e', 'f', 'g', 'h', 'i'].map((x) => tr(td(`<p>${x}</p><p>${x}2</p>`))).join(''),
  'merged cells': tr(td('e', ' colspan="2"')) + tr(td('f', ' rowspan="2"'), td('g')) + tr(td('h')),
  'a picture and a link': tr(td(`<img src="data:image/png;base64,${PNG}">`), td('<a href="https://example.org/">to</a>')),
}
export const clipboard = (rows: string) => {
  const held = new Map([['text/html', `<table>${rows}</table>`], ['text/plain', 'cells']])
  return { files: [], getData: (k: string) => held.get(k) ?? '', setData: (k: string, v: string) => void held.set(k, v) } as unknown as DataTransfer
}

export type Copy = Awaited<ReturnType<typeof join>>
async function join(hub: CollabHub, src: Blob, name: string, base = 0) {
  const client = await DocumentClient.open(src, { worker: false })
  const { editor: ed, st } = await docxHost(client)
  ed.input.sel = () => ed.input.lastSel
  ed.author = () => name
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'd', user: { name }, base })
  return { name, client, ed, st, collab }
}

const run = (r: Inline) => {
  const tc = 'tc' in r && r.tc ? `${r.tc.k}${r.tc.ins ? ' ins' : ''} ${r.tc.author}: ` : ''
  return [tc, r.t === 'text' ? r.text : `<${r.t}>`, r.t === 'text' && r.href ? ` → ${r.href}` : ''].join('')
}
/** what is on the page: texts, their marks and links, items, bookmarks, page breaks, the cells and their spans */
export const shown = (blocks: Block[], plain = false): unknown[] =>
  blocks.map((b) => {
    if (b.t === 'tbl') return b.rows.map((r) => r.cells.map((c) => [`${c.colSpan}×${c.rowSpan}`, ...shown(c.blocks, plain)]))
    if (b.t !== 'p') return b.t
    // (one text in several runs of one look: where a bookmark was beside it, they are kept apart until the file is read again)
    const alike = (x: Inline | undefined, y: Inline) => x?.t === 'text' && y.t === 'text' && run({ ...x, text: '' }) === run({ ...y, text: '' }) && JSON.stringify(x.s) === JSON.stringify(y.s)
    const runs = b.runs.filter((r) => r.t !== 'text' || r.text).reduce<Inline[]>((out, r) => {
      const last = out[out.length - 1]
      if (alike(last, r)) out[out.length - 1] = { ...last, text: (last as { text: string }).text + (r as { text: string }).text } as Inline
      else out.push(r)
      return out
    }, [])
    const text = runs.map(run)
    return [text.join(plain ? '' : '|'), b.marker?.text, ...(plain ? [] : [b.end?.k, b.bm?.join(), !!b.pb])]
  })

export async function cellRoom(names: string[] = ['Ann', 'Bob'], file = cellDoc()) {
  const src = await file
  const hub = new CollabHub()
  const copies: Copy[] = []
  for (const n of names) copies.push(await join(hub, src, n))
  const settle = async () => {
    for (let i = 0; i < 4000; i++) {
      await new Promise<void>((r) => (i < 200 ? setImmediate(r) : setTimeout(r, 2)))
      if (i < 10) continue
      const failed = copies.find((c) => c.collab.status === 'error')
      if (failed) throw new Error(failed.collab.session.error)
      if (copies.every((c) => !c.collab.pending && c.collab.status === 'live' && !c.ed.busy) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  /** what every copy shows, holds and saves; they are to be equal, and the file is to say what is shown */
  const same = async () => {
    await settle()
    const all = await Promise.all(
      copies.map(async (c) => {
        const blob = (await c.client.call('save')) as Blob
        const zip = await ZipArchive.open(new BlobSource(blob))
        const xml = await zip.text('word/document.xml')
        return { shows: shown(c.st.blocks), xml, digest: await c.client.direct('collab.digest'), blob }
      }),
    )
    for (const x of all) {
      expect(x.shows).toEqual(all[0].shows)
      expect(x.xml).toBe(all[0].xml)
      expect(x.digest).toBe(all[0].digest)
    }
    const again = await DocumentClient.open(all[0].blob, { worker: false })
    try {
      expect(shown((await docxHost(again)).st.blocks)).toEqual(all[0].shows)
    } finally {
      again.destroy()
    }
    return copies[0].st.blocks
  }
  /** one more person: from the history of the room, or (`snapshot`) from what the server put together of it */
  const enter = async (name: string, snapshot = false) => {
    let base = 0
    if (snapshot) {
      const open = () => DocumentClient.open(src, { worker: false })
      const server = await open()
      const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('d')!.log, fresh: open })))
      server.destroy()
      expect(hub.snapshot('d', snap)).toBe(true)
      base = snap.seq
    }
    copies.push(await join(hub, src, name, base))
  }
  const close = () => copies.forEach((c) => (c.collab.close(), c.client.destroy()))
  await settle()
  return { copies, settle, same, enter, close }
}

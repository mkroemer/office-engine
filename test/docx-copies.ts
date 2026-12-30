/** Two or more editors of one document in a room, for tests: edits made at the same moment, in either order of arrival. */
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'

const open: { client: DocumentClient; collab?: { close(): void } }[] = []
/** for `afterEach` */
export const closeAll = () => open.splice(0).forEach((x) => (x.collab?.close(), x.client.destroy()))

export async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const x = { client, st: { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 } as DocState }
  open.push(x)
  client.on('docx:blocks', (b) => x.st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, x.st, () => {})
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  return { ...x, ed }
}

export async function join(hub: CollabHub, name: string, src: Blob) {
  const x = await load(src)
  registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
  const wire = { ms: 1 }
  const transport = new MemoryTransport(hub, () => wire.ms)
  const collab = startCollab(x.client, { transport, room: 'd', user: { name } })
  open.push({ client: x.client, collab })
  return { ...x, wire, collab, transport }
}
export type Copy = Awaited<ReturnType<typeof join>>

export async function settle(...cs: Copy[]) {
  for (let i = 0; i < 1000; i++) {
    await Bun.sleep(2)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

export async function room(src: Blob, names = ['a', 'b']) {
  const hub = new CollabHub()
  const copies: Copy[] = []
  for (const name of names) copies.push(await join(hub, name, src))
  await settle(...copies)
  /** each does its edit before any sees another's; `acts[0]` arrives first */
  const atOnce = async (...acts: [Copy, () => void][]) => {
    acts.forEach(([c], i) => (c.wire.ms = 1 + 25 * i))
    for (const [, act] of acts) act()
    await Bun.sleep(25 * acts.length + 15)
    copies.forEach((c) => (c.wire.ms = 1))
    await settle(...copies)
  }
  return { hub, copies, atOnce, late: () => join(hub, 'late', src) }
}

/** the blocks in a line: paragraphs, tables in brackets (`/` between the paragraphs of a cell, `|` cells, `;` rows) */
const said = (blocks: Block[]): string[] =>
  blocks.map((b) => (b.t === 'p' ? (b.pb ? '⏎' : '') + runsText(b.runs as RRun[]) : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => said(c.blocks).join('/')).join('|')).join(';')}]` : '§'))
export const line = (c: { st: DocState }) => said(c.st.blocks).join(' ')
export const bodyOf = async (file: Blob) => /<w:body>([^]*)<\/w:body>/.exec(await (await ZipArchive.open(new BlobSource(file))).text('word/document.xml'))![1]
/** the body as saved: `{ }` around what is in a content control, `|` after each paragraph, `[ ]` around a table */
export const shape = (xml: string) =>
  xml
    .replace(/<w:sdtPr>[^]*?<\/w:sdtPr>/g, '')
    .replace(/<w:br w:type="page"\/>/g, '⏎')
    .replace(/<w:sdt>/g, '{ ')
    .replace(/<\/w:sdt>/g, '} ')
    .replace(/<w:tbl>/g, '[ ')
    .replace(/<\/w:tbl>/g, '] ')
    .replace(/<\/w:p>/g, '| ')
    .replace(/<[^>]*>/g, '')
    .trim()

export const at = (pa: string, o: number, to = pa, p = o): Sel => ({ a: { pa, o }, f: { pa: to, o: p } })

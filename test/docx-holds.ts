/** what the tests of `what a run stands in` share: a document opened in the editor, typed into and saved */
import { DocumentClient } from '../src/core/worker/client'
import type { Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { plen, runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, wordPart, type DocxParts } from './docx-builder'

export const clients: DocumentClient[] = []

export const run = (t: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${t}</w:t></w:r>`
export const p = (...inside: string[]) => `<w:p>${inside.join('')}</w:p>`
export const rangeStart = (id = 1) => `<w:commentRangeStart w:id="${id}"/>`
export const rangeEnd = (id = 1) => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`
export const fld = (type: 'begin' | 'separate' | 'end') => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
export const instr = (text: string) => `<w:r><w:instrText xml:space="preserve"> ${text} </w:instrText></w:r>`
export const field = (code: string, result: string) => fld('begin') + instr(code) + fld('separate') + result + fld('end')
export const sdt = (pr: string, content: string) => `<w:sdt><w:sdtPr>${pr}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`

/** the parts of a document with comments 1 to `n` */
export const commentParts = (n = 1): DocxParts => ({
  files: { 'word/comments.xml': wordPart('comments', Array.from({ length: n }, (_, i) => `<w:comment w:id="${i + 1}" w:author="Ann" w:date="2026-11-01T10:00:00Z"><w:p><w:r><w:t>remark ${i + 1}</w:t></w:r></w:p></w:comment>`).join('')) },
  rels: '<Relationship Id="rIdCm" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>',
  types: '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>',
})

export async function parts(blob: Blob) {
  const zip = await ZipArchive.open(new BlobSource(blob))
  return {
    body: /<w:body>([\s\S]*?)(<w:sectPr[\s\S]*)?<\/w:body>/.exec(await zip.text('word/document.xml'))![1],
    comments: zip.has('word/comments.xml') ? await zip.text('word/comments.xml') : '',
  }
}

export async function openBlob(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  const para = (i = 0) => st.blocks[i] as Paragraph
  const settle = async () => {
    while (ed.busy) await new Promise((r) => setTimeout(r, 2))
    await new Promise((r) => setTimeout(r, 10))
  }
  const text = (i = 0) => runsText(para(i).runs as RRun[])
  const at = (o: number, i = 0) => ({ pa: String(i), o })
  const sel = (a: number, b = a, i = 0): Sel => ({ a: at(a, i), f: at(b, i) })
  /** puts `t` in place of [a, b) of block `i`, as typed there */
  const type = async (t: string, a: number, b = a, i = 0) => {
    opInsert(ed, sel(a, b, i), t)
    await settle()
  }
  /** as `type`, over the first place `what` reads in the block's text (objects are U+FFFC) */
  const over = (what: string, t: string, i = 0) => {
    const a = text(i).indexOf(what)
    if (a < 0) throw new Error(`no ${what} in ${text(i)}`)
    return type(t, a, a + what.length, i)
  }
  const erase = async (a: number, b: number, i = 0) => {
    opDelete(ed, sel(a, b, i))
    await settle()
  }
  const enter = async (o: number, i = 0) => {
    opEnter(ed, sel(o, o, i))
    await settle()
  }
  const save = async () => parts((await client.call('save')) as Blob)
  const end = (i = 0) => plen(para(i).runs as RRun[])
  return { client, ed, st, para, text, sel, type, over, erase, enter, save, settle, end }
}

export const open = async (body: string, extra: DocxParts = {}) => openBlob(await bareDocx(body, extra))

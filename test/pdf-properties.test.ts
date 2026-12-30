/** A PDF says what the file says of itself (`docProps/core.xml`): title, author, subject, keywords and language (#335). */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { ZipArchive } from '../src/core/zip'
import { writeZip } from '../src/core/zipwrite'
import { BlobSource } from '../src/core/source'
import { OpcPackage } from '../src/core/opc'
import { Engine } from '../src/core/worker/engine'
import type { PdfExport } from '../src/core/worker/protocol'
import { bareDocx, para } from './docx-builder'
import { book } from './xlsx-builder'

const core = (body: string) =>
  `<?xml version="1.0" encoding="UTF-8"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">${body}</cp:coreProperties>`
const ALL = core('<dc:title>Jahresbericht (Entwurf)</dc:title><dc:creator>Test Author</dc:creator><dc:subject>Numbers</dc:subject><cp:keywords>one, two</cp:keywords><dc:language>de-DE</dc:language>')

/** `file` with its core properties replaced */
async function withCore(file: Blob, xml: string): Promise<Blob> {
  const zip = await ZipArchive.open(new BlobSource(file))
  const pkg = new OpcPackage(zip)
  const parts = new Map<string, Uint8Array | string>()
  for (const { name } of zip.list()) parts.set(name, new Uint8Array(await (await pkg.blob(name)).arrayBuffer()))
  parts.set('docProps/core.xml', xml)
  return writeZip(parts, file.type)
}

async function pdf(file: Blob, name: string, opts: PdfExport = {}): Promise<string> {
  const engine = new Engine(() => {})
  await engine.open(file, { name })
  if (name.endsWith('.docx')) await engine.call('docx.start', [])
  const out = (await engine.call('pdf', [opts])) as Blob
  return new TextDecoder('latin1').decode(new Uint8Array(await out.arrayBuffer()))
}

/** a string of the document information dictionary, or of the catalog */
function said(file: string, key: string): string | undefined {
  const m = new RegExp(`/${key} ?(?:\\(((?:\\\\.|[^\\\\)])*)\\)|<([0-9A-F]+)>)`).exec(file)
  if (!m) return undefined
  if (m[1] !== undefined) return m[1].replace(/\\(.)/g, '$1')
  return new TextDecoder('utf-16be').decode(Uint8Array.from(m[2].match(/../g)!, (h) => parseInt(h, 16)).subarray(2))
}
/** what the information dictionary and the catalog say (an outline has /Title entries of its own) */
const info = (file: string) => {
  const before = file.slice(0, file.lastIndexOf('/Producer'))
  const own = before.slice(before.lastIndexOf(' obj'))
  const catalog = /<<\/Type\/Catalog.*?>>\nendobj/s.exec(file)?.[0] ?? ''
  const all = ['Title', 'Author', 'Subject', 'Keywords'].map((k) => [k, said(own, k)]).concat([['Lang', said(catalog, 'Lang')]])
  return Object.fromEntries(all.filter(([, v]) => v !== undefined))
}
const FILE = { Title: 'Jahresbericht (Entwurf)', Author: 'Test Author', Subject: 'Numbers', Keywords: 'one, two', Lang: 'de-DE' }

const docx = () => bareDocx(para('text'), { rPrDefault: '<w:lang w:val="fr-FR"/>' })

describe('the properties of a PDF', () => {
  test('a document, a workbook and a presentation give theirs', async () => {
    const deck = new Blob([new Uint8Array(readFileSync('playground/public/samples/sample.pptx'))])
    const sheets = await book({ sheets: [{ name: 'A', rows: '<row r="1"><c r="A1"><v>1</v></c></row>' }] })
    for (const [file, name] of [[await docx(), 'a.docx'], [sheets, 'a.xlsx'], [deck, 'a.pptx']] as const) {
      const out = await pdf(await withCore(file, ALL), name)
      expect(info(out)).toEqual(FILE)
      expect(out).toContain('/DisplayDocTitle true')
    }
  })

  test("the host's options win over the file, and a fallback title does not", async () => {
    const file = await withCore(await docx(), ALL)
    const out = await pdf(file, 'a.docx', { title: 'T', author: 'A', subject: 'S', keywords: 'K', lang: 'en-GB' })
    expect(info(out)).toEqual({ Title: 'T', Author: 'A', Subject: 'S', Keywords: 'K', Lang: 'en-GB' })
    expect(info(await pdf(file, 'a.docx', { fallbackTitle: 'name' }))).toEqual(FILE)
    expect(info(await pdf(await docx(), 'a.docx', { fallbackTitle: 'name' })).Title).toBe('name')
  })

  test('a file that says nothing gets nothing but the language of its text', async () => {
    const out = await pdf(await docx(), 'a.docx')
    expect(info(out)).toEqual({ Lang: 'fr-FR' })
    expect(out).not.toContain('/DisplayDocTitle')
  })

  test('what is no language tag, and control characters, do not go into the file', async () => {
    const out = await pdf(await withCore(await docx(), core('<dc:title>a&#10;b</dc:title><dc:language>x) /Evil (</dc:language>')), 'a.docx', { lang: '>>' })
    expect(info(out)).toEqual({ Title: 'a b', Lang: 'fr-FR' })
    expect(out).not.toContain('Evil')
  })

  test('a damaged part of properties is left out', async () => {
    const out = await pdf(await withCore(await docx(), '<cp:coreProperties'), 'a.docx')
    expect(info(out)).toEqual({ Lang: 'fr-FR' })
  })

  test('a file built here from another kind states no language it did not have', async () => {
    const out = await pdf(new Blob(['# Heading\n\ntext\n']), 'a.md')
    expect(said(out, 'Lang')).toBeUndefined()
    expect(said(out, 'Author')).toBeUndefined()
  })
})

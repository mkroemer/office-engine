/**
 * PDF files for the PDF view's tests and the playground, written by the engine's own PDF writer in the fonts every PDF
 * reader has (Helvetica: no font file embedded, nothing licensed): the sample (portrait pages and a landscape one, a
 * link, an outline) and long files of numbered pages.
 */
import { createHash } from 'node:crypto'
import { FontBook } from '../src/core/font/book'
import { layoutParagraphs, type ParaSpec, type RunStyle } from '../src/core/draw/text'
import type { DrawItem, Page, Rgba } from '../src/core/draw/types'
import { writePdf } from '../src/core/pdf/writer'

const INK: Rgba = { r: 32, g: 33, b: 36, a: 1 }
const ACCENT: Rgba = { r: 26, g: 115, b: 232, a: 1 }
/** Letter, in px */
const W = 816
const H = 1056
const MARGIN = 96

const style = (size: number, over: Partial<RunStyle> = {}): RunStyle => ({ font: 'Helvetica', size, color: INK, ...over })
const para = (runs: ParaSpec['runs'], over: Partial<ParaSpec> = {}): ParaSpec => ({ runs, align: 'left', marL: 0, indent: 0, before: 0, after: 12, emptySize: 14, lineMult: 1.35, ...over })
const text = (s: string, size = 14, over: Partial<RunStyle> = {}) => ({ text: s, style: style(size, over) })

async function page(paras: ParaSpec[], title: string, w = W, h = H): Promise<Page> {
  const book = new FontBook([])
  const out = await layoutParagraphs(book, paras, w - MARGIN * 2)
  const items: DrawItem[] = [{ t: 'group', transform: [1, 0, 0, 1, MARGIN, MARGIN], items: out.items }]
  return { w, h, items, title }
}

/** the playground's sample.pdf: three Letter pages and a landscape one, a link, an outline of the pages' titles */
export async function samplePdf(): Promise<Uint8Array> {
  const pages = [
    await page(
      [
        para([text('office-engine', 34, { bold: true })], { after: 6 }),
        para([text('A PDF file, shown as it is', 18, { color: { r: 95, g: 99, b: 104, a: 1 } })], { after: 28 }),
        para([text('The pages of a PDF file are drawn by pdf.js, and its text is laid over them: select it with the mouse, copy it, find it.')]),
        para([text('The quick brown fox jumps over the lazy dog.')]),
        para([text('Read more on '), text('p10node.github.io/office-engine', 14, { color: ACCENT, underline: true, href: 'https://p10node.github.io/office-engine/' }), text('.')]),
      ],
      'office-engine',
    ),
    await page(
      [
        para([text('Quarterly numbers', 24, { bold: true })], { after: 16 }),
        para([text('Revenue grew 24% over the quarter, units 18%, and the margin held at 31%.')]),
        para([text('North led the regions; East and West followed within two points of each other.')]),
      ],
      'Quarterly numbers',
    ),
    await page(
      [
        para([text('Pages and zoom', 24, { bold: true })], { after: 16 }),
        para([text('Only the pages near the view are drawn: a long file opens at once and scrolls smoothly.')]),
        para([text('Zoom in and out, or fit the width of the page to the view.')]),
      ],
      'Pages and zoom',
    ),
    await page(
      [
        para([text('A landscape page', 24, { bold: true })], { after: 16 }),
        para([text('Pages of a file need not share a size: this one is turned on its side.')]),
      ],
      'A landscape page',
      H,
      W,
    ),
  ]
  return writePdf(pages, { title: 'office-engine sample', author: 'office-engine' })
}

/** a file of `count` Letter pages, each saying its number ("Page 12 of 300") */
export async function longPdf(count: number): Promise<Uint8Array> {
  const pages: Page[] = []
  for (let i = 1; i <= count; i++) pages.push(await page([para([text(`Page ${i} of ${count}`, 28, { bold: true })]), para([text(`Text of page ${i}.`)])], `Page ${i}`))
  return writePdf(pages, { title: `${count} pages` })
}

/**
 * A file of `pages` pages of 595 × 842 pt with a bookmark and, on the first page, a link to `dest` (`/XYZ 100 700 null`,
 * what comes after the page) on page `on`, turned by its `/Rotate`. The word "Target" stands at `at`, as it is read
 * once turned.
 */
export function destPdf({ dest, rotate = 0, on = 2, pages = 3, at = [100, 700] }: { dest: string; rotate?: number; on?: number; pages?: number; at?: [number, number] }): Uint8Array {
  const kid = (i: number) => 6 + i * 2
  const m = { 90: '0 1 -1 0', 180: '-1 0 0 -1', 270: '0 -1 1 0' }[rotate] ?? '1 0 0 1'
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R /Outlines 4 0 R >>',
    `<< /Type /Pages /Kids [${Array.from({ length: pages }, (_, i) => `${kid(i)} 0 R`).join(' ')}] /Count ${pages} >>`,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    '<< /First 5 0 R /Last 5 0 R /Count 1 >>',
    `<< /Title (To the target) /Parent 4 0 R /Dest [${kid(on - 1)} 0 R ${dest}] >>`,
  ]
  for (let i = 0; i < pages; i++) {
    const mine = i === on - 1
    const text = `BT /F1 20 Tf ${mine ? `${m} ${at.join(' ')} Tm (Target) Tj` : `100 700 Td (Page ${i + 1}) Tj`} ET`
    const link = i ? '' : ` /Annots [<< /Type /Annot /Subtype /Link /Rect [90 690 200 725] /Border [0 0 0] /Dest [${kid(on - 1)} 0 R ${dest}] >>]`
    objects.push(`<< /Type /Page /Parent 2 0 R${mine && rotate ? ` /Rotate ${rotate}` : ''} /MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R >> >> /Contents ${kid(i) + 1} 0 R${link} >>`, `<< /Length ${text.length} >>\nstream\n${text}\nendstream`)
  }
  return pdfOf(objects)
}

/** the file of these objects, numbered from 1, the first the catalog */
function pdfOf(objects: string[]): Uint8Array {
  let out = '%PDF-1.4\n'
  const at = objects.map((b, i) => {
    const o = out.length
    out += `${i + 1} 0 obj\n${b}\nendobj\n`
    return `${String(o).padStart(10, '0')} 00000 n \n`
  })
  return new TextEncoder().encode(`${out}xref\n0 ${objects.length + 1}\n0000000000 65535 f \n${at.join('')}trailer << /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${out.length}\n%%EOF`)
}

/**
 * A page of 595 × 842 pt for each list of annotations. An annotation is written as it stands, as object 10, 11… (on
 * through the at most five pages); lines of text at 700 and 600 pt. `widths`: of pages that are not 595 wide.
 */
export function notedPdf(pages: readonly (readonly string[])[], rotate = 0, widths: readonly number[] = []): Uint8Array {
  const text = 'BT /F1 20 Tf 100 700 Td (The price was agreed in May) Tj 0 -100 Td (and holds for the year) Tj ET'
  // (objects 5 to 9 are the pages)
  const objects = ['<< /Type /Catalog /Pages 2 0 R >>', '', '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>', `<< /Length ${text.length} >>\nstream\n${text}\nendstream`, ...Array.from({ length: 5 }, () => 'null')]
  const notes: string[] = []
  const kids = pages.map((list, i) => {
    const refs = list.map((a) => `${10 + notes.push(a) - 1} 0 R`)
    if (i > 4) throw new Error('at most five pages')
    objects[4 + i] = `<< /Type /Page /Parent 2 0 R${rotate ? ` /Rotate ${rotate}` : ''} /MediaBox [0 0 ${widths[i] ?? 595} 842] /Resources << /Font << /F1 3 0 R >> >> /Contents 4 0 R /Annots [${refs.join(' ')}] >>`
    return `${5 + i} 0 R`
  })
  objects[1] = `<< /Type /Pages /Kids [${kids.join(' ')}] /Count ${pages.length} >>`
  return pdfOf([...objects, ...notes])
}

/** a page of each size (points), with its number on it */
export function sizedPdf(sizes: readonly (readonly [number, number])[]): Uint8Array {
  const objects = ['<< /Type /Catalog /Pages 2 0 R >>', `<< /Type /Pages /Kids [${sizes.map((_, i) => `${4 + i * 2} 0 R`).join(' ')}] /Count ${sizes.length} >>`, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>']
  sizes.forEach(([w, h], i) => {
    const text = `BT /F1 40 Tf 60 ${h - 80} Td (Page ${i + 1}) Tj ET`
    objects.push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${w} ${h}] /Resources << /Font << /F1 3 0 R >> >> /Contents ${5 + i * 2} 0 R >>`, `<< /Length ${text.length} >>\nstream\n${text}\nendstream`)
  })
  return pdfOf(objects)
}

/** `pages` pages of two lines each, "First line of page N" at the top and "Last line of page N" at the bottom; `pad`: bytes of comment in each page's content, for a file read in many parts */
export function linesPdf(pages: number, pad = 0, second?: string): Uint8Array {
  // (the page objects first, their contents after: pdf.js walks the former to open the file, the latter are read page by page)
  const page = (i: number) => 4 + i
  const objects = ['<< /Type /Catalog /Pages 2 0 R >>', `<< /Type /Pages /Kids [${Array.from({ length: pages }, (_, i) => `${page(i)} 0 R`).join(' ')}] /Count ${pages} >>`, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>']
  for (let i = 0; i < pages; i++) objects.push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R >> >> /Contents ${page(pages + i)} 0 R >>`)
  const filler = `%${'x'.repeat(98)}\n`.repeat(Math.ceil(pad / 100))
  for (let i = 0; i < pages; i++) {
    // (`second`: what page 2 holds in place of its two lines; empty, a drawing and no text)
    const lines = `BT /F1 20 Tf 60 770 Td (First line of page ${i + 1}) Tj 0 -700 Td (Last line of page ${i + 1}) Tj ET`
    const text = filler + (i === 1 && second !== undefined ? second || '100 100 200 200 re f' : lines)
    objects.push(`<< /Length ${text.length} >>\nstream\n${text}\nendstream`)
  }
  return pdfOf(objects)
}

/** a page saying "Unlocked", encrypted with `password` to open (the standard handler, 40-bit RC4: ISO 32000-1, 7.6.3) */
export function lockedPdf(password: string): Uint8Array {
  const PAD = Buffer.from('28BF4E5E4E758A4164004E56FFFA01082E2E00B6D0683E802F0CA9FE6453697A', 'hex')
  const padded = (p: string) => Buffer.concat([Buffer.from(p, 'latin1'), PAD]).subarray(0, 32)
  const md5 = (...parts: Uint8Array[]) => createHash('md5').update(Buffer.concat(parts)).digest()
  const rc4 = (key: Uint8Array, data: Uint8Array) => {
    const S = Uint8Array.from({ length: 256 }, (_, i) => i)
    for (let i = 0, j = 0; i < 256; i++) {
      j = (j + S[i] + key[i % key.length]) & 255
      ;[S[i], S[j]] = [S[j], S[i]]
    }
    let i = 0
    let j = 0
    return Buffer.from(data.map((b) => {
      i = (i + 1) & 255
      j = (j + S[i]) & 255
      ;[S[i], S[j]] = [S[j], S[i]]
      return b ^ S[(S[i] + S[j]) & 255]
    }))
  }
  const id = md5(Buffer.from('office-engine test'))
  const P = -4
  const owner = rc4(md5(padded(password)).subarray(0, 5), padded(password))
  const flags = Buffer.alloc(4)
  flags.writeInt32LE(P)
  const key = md5(padded(password), owner, flags, id).subarray(0, 5)
  const user = rc4(key, PAD)
  const hex = (b: Uint8Array) => `<${Buffer.from(b).toString('hex')}>`
  const text = 'BT /F1 20 Tf 100 700 Td (Unlocked) Tj ET'
  // (an object's own key: the file's, its number and generation)
  const sealed = rc4(md5(key, Buffer.from([4, 0, 0, 0, 0])).subarray(0, 10), Buffer.from(text))
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
    `<< /Length ${sealed.length} >>\nstream\n${sealed.toString('latin1')}\nendstream`,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    `<< /Filter /Standard /V 1 /R 2 /O ${hex(owner)} /U ${hex(user)} /P ${P} >>`,
  ]
  let out = '%PDF-1.4\n'
  const at = objects.map((b, i) => {
    const o = out.length
    out += `${i + 1} 0 obj\n${b}\nendobj\n`
    return `${String(o).padStart(10, '0')} 00000 n \n`
  })
  const trailer = `trailer << /Size ${objects.length + 1} /Root 1 0 R /Encrypt 6 0 R /ID [${hex(id)} ${hex(id)}] >>`
  return Buffer.from(`${out}xref\n0 ${objects.length + 1}\n0000000000 65535 f \n${at.join('')}${trailer}\nstartxref\n${out.length}\n%%EOF`, 'latin1')
}

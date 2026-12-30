/**
 * "Keep with next" on the paragraphs of table rows (#754): the rows stay on one page, in the PDF and by the view's
 * pagination, which decide by `keep-rows.ts`.
 */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import { DocxDocument } from '../src/core/docx/parser'
import { docxPages, readDocx } from '../src/core/docx/layout'
import type { DrawItem, Page } from '../src/core/draw/types'
import type { Block } from '../src/core/docx/types'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { paginate, type Lines } from '../src/react/docx/paginate'
import { bareDocx, para } from './docx-builder'
import { testFont } from './font-builder'

const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
/** a character 16 px wide, a line 16 px high: a letter page with margins of an inch holds 54 */
const RPR = '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="24"/>'
const PAGE = 54

async function open(body: string) {
  const blob = await bareDocx(body, { rPrDefault: RPR })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  return readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
}

/** the words of each page of the PDF */
async function pdf(body: string): Promise<string[][]> {
  const pages = await docxPages(await open(body), { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async () => null })
  return pages.map((p) => {
    const found: { x: number; y: number; text: string }[] = []
    const walk = (items: DrawItem[]) => items.forEach((it) => (it.t === 'group' ? walk(it.items) : it.t === 'text' ? found.push(it) : undefined))
    walk((p as Page).items)
    return found.sort((a, b) => a.y - b.y || a.x - b.x).map((t) => t.text)
  })
}

/** the same pages by the view's pagination, with the heights of one line a paragraph or row (a row of `tall` lines) */
async function view(body: string, tall: Record<string, number> = {}, cols = 1): Promise<string[][]> {
  const { blocks } = await open(body)
  const text = (b: Block): string => (b.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('') : '')
  const rowText = (b: Block & { t: 'tbl' }, r: number) => text(b.rows[r].cells[0].blocks[0])
  const heights = new WeakMap<Block, number>()
  const lines = new WeakMap<Block, Lines>()
  for (const b of blocks) {
    const ys = [0]
    if (b.t === 'tbl') {
      b.rows.forEach((_, r) => ys.push(ys[r] + 16 * (tall[rowText(b, r)] ?? 1)))
      let head = 0
      while (b.rows[head]?.header) head++
      lines.set(b, { ys, head })
    } else ys.push(16)
    heights.set(b, ys[ys.length - 1])
    if (b.t === 'p') lines.set(b, { ys })
  }
  return paginate(blocks, heights, blocks.length, PAGE * 16, cols, undefined, lines).map((p) => {
    const out: string[] = []
    for (let i = p.start; i < p.end; i++) {
      const b = blocks[i]
      if (b.t !== 'tbl') out.push(text(b))
      else {
        const from = i === p.start ? p.from : 0
        const to = i === p.end - 1 && p.to !== undefined ? p.to : b.rows.length
        for (let r = from; r < to; r++) out.push(rowText(b, r))
      }
    }
    return out.filter(Boolean)
  })
}

const KEEP = '<w:keepNext/>'
const cell = (text: string, pPr = '') => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para(text, pPr)}</w:tc>`
const row = (text: string, pPr = '', trPr = '<w:cantSplit/>', second = '') => `<w:tr><w:trPr>${trPr}</w:trPr>${cell(text, pPr)}${second}</w:tr>`
const tbl = (...rows: string[]) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.join('')}</w:tbl>`
const before = (n: number) => Array.from({ length: n }, (_, i) => para(`p${i}`)).join('')
const signature = tbl(row('Title', KEEP), row('Sign', KEEP), row('Name', KEEP)) + para('End')

/** the page each of `words` is on, by both, which agree */
async function pages(body: string, words: string[], tall?: Record<string, number>, cols?: number) {
  const of = (got: string[][]) => words.map((w) => got.findIndex((p) => p.includes(w)) + 1)
  const a = of(await pdf(body))
  expect(of(await view(body, tall, cols))).toEqual(a)
  return a
}

describe('rows kept with the next', () => {
  const rows = ['Title', 'Sign', 'Name', 'End']

  test('the rows of the issue move together', async () => {
    expect(await pages(before(PAGE - 4) + signature, rows)).toEqual([1, 1, 1, 1])
    expect(await pages(before(PAGE - 3) + signature, rows)).toEqual([2, 2, 2, 2])
    expect(await pages(before(PAGE - 2) + signature, rows)).toEqual([2, 2, 2, 2])
    expect(await pages(before(PAGE - 1) + signature, rows)).toEqual([2, 2, 2, 2])
  })

  test('the paragraph before goes with them', async () => {
    expect(await pages(before(PAGE - 4) + para('Lead', KEEP) + signature, ['Lead', ...rows])).toEqual([2, 2, 2, 2, 2])
  })

  test('the last row goes with the paragraph after the table only when it keeps with next', async () => {
    const t = tbl(row('a', KEEP), row('b')) + para('End')
    expect(await pages(before(PAGE - 2) + t, ['a', 'b', 'End'])).toEqual([1, 1, 2])
    const k = tbl(row('a', KEEP), row('b', KEEP)) + para('End')
    expect(await pages(before(PAGE - 2) + k, ['a', 'b', 'End'])).toEqual([2, 2, 2])
    const alone = tbl(row('a'), row('b', KEEP)) + para('End')
    expect(await pages(before(PAGE - 2) + alone, ['a', 'b', 'End'])).toEqual([1, 2, 2])
  })

  test('only the first paragraph of the first cell counts', async () => {
    const other = tbl(row('a', '', '<w:cantSplit/>', cell('x', KEEP)), row('b')) + para('End')
    expect(await pages(before(PAGE - 1) + other, ['a', 'b'])).toEqual([1, 2])
  })

  test('rows higher than a page are let go', async () => {
    const long = tbl(...Array.from({ length: 70 }, (_, i) => row(`r${i}`, KEEP))) + para('End')
    expect(await pages(before(10) + long, ['r0', 'r43', 'r44', 'r69', 'End'])).toEqual([1, 1, 2, 2, 2])
    // (a paragraph before it that keeps with next is let go too, and stays with the first row)
    expect(await pages(before(10) + para('Lead', KEEP) + long, ['Lead', 'r0'])).toEqual([1, 1])
  })

  test('header rows go with the rows kept, and repeat above them', async () => {
    const head = '<w:cantSplit/><w:tblHeader/>'
    const t = tbl(row('H', '', head), row('a'), row('b'), row('c', KEEP), row('d')) + para('End')
    expect(await pages(before(PAGE - 4) + t, ['b', 'c', 'd'])).toEqual([1, 2, 2])
    expect((await pdf(before(PAGE - 4) + t))[1].slice(0, 2)).toEqual(['H', 'c'])
    // kept from the first body row on: the header rows are not left alone at the foot
    const from = tbl(row('H', '', head), row('a', KEEP), row('b', KEEP), row('c')) + para('End')
    expect(await pages(before(PAGE - 3) + from, ['H', 'a', 'c'])).toEqual([2, 2, 2])
  })

  test('in text columns the rows move to the next page together from the last column', async () => {
    const two = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:num="2" w:space="720"/></w:sectPr></w:pPr></w:p>'
    expect(await pages(before(PAGE * 2 - 2) + signature + two, rows.slice(0, 3), undefined, 2)).toEqual([2, 2, 2])
    expect(await pages(before(PAGE - 2) + signature + two, rows.slice(0, 3), undefined, 2)).toEqual([1, 1, 1])
  })

  test('without "keep with next" the table is cut as before', async () => {
    const t = tbl(row('a'), row('b'), row('c')) + para('End')
    expect(await pages(before(PAGE - 1) + t, ['a', 'b', 'c'])).toEqual([1, 2, 2])
  })
})

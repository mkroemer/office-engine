/**
 * Alignment of right-to-left paragraphs of an .odt. LibreOffice up to 25.8 reads start / left as the left side and end /
 * right as the right one in them too; later ones read start and end as the line's. left and right mean the side to both.
 */
import { afterEach, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { odtFile, STYLES } from './odt-builder'

const clients: DocumentClient[] = []
afterEach(async () => {
  for (const c of clients.splice(0)) await c.destroy()
})

async function editor(file: Blob) {
  const client = await DocumentClient.open(file, { worker: false, nativeOdf: true, name: 'a.odt' })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (blocks) => st.blocks.push(...blocks))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  let at: unknown = null
  ed.input.sel = () => at as never
  ed.input.readSel = () => null
  const select = (i: number) => (at = ed.input.lastSel = { a: { pa: String(i), o: 0 }, f: { pa: String(i), o: 2 } })
  const settle = async () => {
    while (ed.busy) await Bun.sleep(1)
  }
  const align = () => st.blocks.map((b) => (b as Paragraph).ps.align)
  const saved = async () => {
    await settle()
    const out = await client.call('save')
    const zip = await ZipArchive.open(new BlobSource(out))
    const [content, styles] = [await zip.text('content.xml'), await zip.text('styles.xml')]
    const said = (xml: string, name: string) => new RegExp(`<style:style [^>]*?style:name="${name}"[^>]*?(?:/>|>.*?</style:style>)`).exec(xml)?.[0].match(/fo:text-align="(\w+)"/)?.[1]
    /** what each paragraph's own style says */
    const own = [...content.matchAll(/<text:p text:style-name="([^"]+)"/g)].map((m) => said(content, m[1]!))
    return { out, own, named: (name: string) => said(styles, name) }
  }
  return { ed, st, select, settle, align, saved }
}

const auto = (name: string, attrs: string, parent = 'Standard') => `<style:style style:name="${name}" style:family="paragraph" style:parent-style-name="${parent}"><style:paragraph-properties${attrs}/></style:style>`
const named = (name: string, attrs: string) => auto(name, attrs).replace('<style:style ', '<style:style style:class="text" ')
const styles = STYLES.replace('</office:styles>', `${named('Rtl', ' style:writing-mode="rl-tb"')}${named('Ended', ' fo:text-align="end"')}${named('Both', ' style:writing-mode="rl-tb" fo:text-align="start"')}</office:styles>`)
const p = (style: string) => `<text:p text:style-name="${style}">שלום</text:p>`
const rl = ' style:writing-mode="rl-tb"'

test('right to left by the paragraph itself or by its style, aligned by itself or by its style: start and end are sides of the page', async () => {
  const body = ['A', 'B', 'C', 'D', 'E', 'Both', 'F', 'G'].map(p).join('')
  const all = [
    auto('A', `${rl} fo:text-align="end"`),
    auto('B', `${rl} fo:text-align="start"`),
    // the direction from a style
    auto('C', ' fo:text-align="end"', 'Rtl'),
    auto('D', ' fo:text-align="left"', 'Rtl'),
    // the alignment alone from a style
    auto('E', rl, 'Ended'),
    // a left-to-right paragraph of a right-to-left style keeps the side
    auto('F', ' style:writing-mode="lr-tb"', 'Both'),
    auto('G', '', 'Ended'),
  ].join('')
  const e = await editor(await odtFile({ body, auto: all, styles }))
  expect(e.align()).toEqual(['right', 'left', 'right', 'left', 'right', 'left', 'left', 'right'])
})

test('a right-to-left paragraph saves left and right, a left-to-right one start and end', async () => {
  const body = ['A', 'B', 'C', 'D'].map(p).join('')
  const all = [auto('A', rl), auto('B', '', 'Rtl'), auto('C', rl, 'Ended'), auto('D', '')].join('')
  const e = await editor(await odtFile({ body, auto: all, styles }))
  const set = async (i: number, to: 'left' | 'right') => {
    e.select(i)
    e.ed.setPara({ align: to }, { align: to })
    await e.settle()
  }
  await set(0, 'right')
  await set(1, 'left')
  await set(2, 'left')
  await set(3, 'right')
  const file = await e.saved()
  expect(file.own).toEqual(['right', 'left', 'left', 'end'])
  expect((await editor(file.out)).align()).toEqual(['right', 'left', 'left', 'right'])
})

test('a style that leaves the direction to the page takes it from the style under it, when it is read and when it is written', async () => {
  const more = STYLES.replace('</office:styles>', `${named('Rtl', rl)}${auto('Paged', ' style:writing-mode="page"', 'Rtl')}</office:styles>`)
  const e = await editor(await odtFile({ body: p('Paged') + p('P'), auto: auto('P', ' style:writing-mode="page"', 'Paged'), styles: more }))
  for (const i of [0, 1]) {
    e.select(i)
    e.ed.setPara({ align: 'right' }, { align: 'right' })
    await e.settle()
  }
  const file = await e.saved()
  expect(file.own).toEqual(['right', 'right'])
  expect((await editor(file.out)).align()).toEqual(['right', 'right'])
})

test('a right-to-left style given another alignment saves the side of the page', async () => {
  const e = await editor(await odtFile({ body: p('Rtl') + p('Rtl'), styles }))
  e.select(0)
  e.ed.setPara({ align: 'left' }, { align: 'left' })
  await e.settle()
  await e.ed.updateStyle('Rtl')
  await e.settle()
  const file = await e.saved()
  expect(file.named('Rtl')).toBe('left')
  expect((await editor(file.out)).align()).toEqual(['left', 'left'])
})

test('where a page of the file is right to left, a paragraph that takes its direction from the page saves left and right too', async () => {
  const pages = styles.replace('<style:page-layout-properties ', '<style:page-layout-properties style:writing-mode="rl-tb" ')
  const e = await editor(await odtFile({ body: p('Standard'), styles: pages }))
  e.select(0)
  e.ed.setPara({ align: 'right' }, { align: 'right' })
  await e.settle()
  expect((await e.saved()).own).toEqual(['right'])
})

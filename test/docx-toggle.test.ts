/** Bold, italic, underline, strike, super- and subscript on a selection: on for all of it, unless all of it has it (#342) */
import { afterEach, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, para } from './docx-builder'

const clients: DocumentClient[] = []
afterEach(() => {
  for (const client of clients.splice(0)) client.destroy()
})

async function editor(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (blocks) => st.blocks.push(...blocks))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  const select = (a: [string, number], f: [string, number]) => {
    const sel: Sel = { a: { pa: a[0], o: a[1] }, f: { pa: f[0], o: f[1] } }
    ed.input.lastSel = sel
    return ed.state(sel)
  }
  /** the text of each paragraph, what is bold in brackets */
  const bold = () => st.blocks.map((b) => (b as Paragraph).runs.map((r) => (r.t !== 'text' ? '*' : r.s.b ? `[${r.text}]` : r.text)).join('').replaceAll('][', ''))
  return { client, ed, st, select, bold }
}

const run = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`

test('a selection that starts bold gets bold whole, then loses it; the button says what all of it has', async () => {
  const { client, ed, select, bold } = await editor(await bareDocx(p(run('Bold', '<w:b/>'), run('Part plain'), run('end', '<w:b/>'))))
  expect(select(['0', 0], ['0', 17])).toMatchObject({ b: false })
  // (a caret, and a selection of bold text alone, have it)
  expect(select(['0', 0], ['0', 4])).toMatchObject({ b: true })
  expect(select(['0', 2], ['0', 2])).toMatchObject({ b: true })
  expect(select(['0', 17], ['0', 0])).toMatchObject({ b: false })
  ed.toggle('b')
  expect(bold()).toEqual(['[BoldPart plainend]'])
  expect(ed.state()).toMatchObject({ b: true })
  const again = await editor(await client.call('save'))
  expect(again.bold()).toEqual(['[BoldPart plainend]'])
  ed.toggle('b')
  expect(bold()).toEqual(['BoldPart plainend'])
  ed.undo()
  ed.undo()
  expect(bold()).toEqual(['[Bold]Part plain[end]'])
  ed.redo()
  expect(bold()).toEqual(['[BoldPart plainend]'])
})

test('of several paragraphs, all of them; an empty one and a paragraph only reached do not count, a symbol does as text', async () => {
  const sym = '<w:r><w:rPr><w:b/></w:rPr><w:sym w:font="Wingdings" w:char="F0E0"/></w:r>'
  const { ed, select, bold } = await editor(await bareDocx(p(run('one', '<w:b/>')) + para('') + p(run('two', '<w:b/>'), sym) + p(run('plain'))))
  // (the whole of the first three, up to the start of the fourth)
  expect(select(['0', 0], ['3', 0])).toMatchObject({ b: true })
  ed.toggle('b')
  expect(bold()).toEqual(['one', '', 'two*', 'plain'])
  ed.undo()
  expect(select(['0', 0], ['3', 1])).toMatchObject({ b: false })
  ed.toggle('b')
  expect(bold()).toEqual(['[one]', '', '[two]*', '[p]lain'])
})

test('italic, underline, strike and superscript follow the same rule; paint format takes the first character', async () => {
  const { ed, st, select } = await editor(await bareDocx(p(run('ab', '<w:i/><w:strike/><w:u w:val="double"/><w:vertAlign w:val="superscript"/>'), run('cd'))))
  expect(select(['0', 0], ['0', 2])).toMatchObject({ i: true, u: true, strike: true, va: 'sup' })
  const all = select(['0', 0], ['0', 4])!
  expect([all.i, all.u, all.strike, all.va]).toEqual([false, false, false, undefined])
  ed.copyFormat()
  expect(ed.painter).toMatchObject({ i: true, u: 'single', strike: true, va: 'sup' })
  for (const k of ['i', 'u', 'strike'] as const) ed.toggle(k)
  expect(ed.state()).toMatchObject({ i: true, u: true, strike: true })
  expect((st.blocks[0] as Paragraph).runs.map((r) => (r.t === 'text' ? r.s.u : ''))).toEqual(['single', 'single'])
})

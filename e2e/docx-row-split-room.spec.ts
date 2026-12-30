/** Typing at the cut of a table row while someone else in the room changes the text above it (#766) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import type { Paragraph, Table } from '../src/core/docx/types'
import { docxBlocks, paraText, useBrowser, viewer } from './harness'

useBrowser()

const PORT = 19_000 + Math.floor(Math.random() * 1000)
const HTTP = `http://localhost:${PORT}`
let server: ReturnType<typeof Bun.spawn> | null = null
beforeAll(async () => {
  server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  for (let i = 0; i < 100; i++) {
    try {
      if ((await fetch(HTTP)).ok) return
    } catch {
      // not listening yet
    }
    await Bun.sleep(50)
  }
  throw new Error('collab server did not start')
})
afterAll(() => server?.kill())

const EXACT = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>'
const p = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`
const lines = (n: number, of: string) => `<w:p>${Array.from({ length: n }, (_, i) => `<w:r><w:t>${of}${i + 1}</w:t>${i < n - 1 ? '<w:br/>' : ''}</w:r>`).join('')}</w:p>`
const BODY =
  Array.from({ length: 40 }, (_, i) => p(`q${i + 1}`)).join('') +
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${lines(30, 'a')}</w:tc></w:tr></w:tbl>` +
  p('After')

test('typing at the cut goes on where it was as others add and take lines above', async () => {
  const id = 'e2e-' + Math.random().toString(36).slice(2, 8)
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: await (await bareDocx(BODY, { pPrDefault: EXACT })).arrayBuffer(), headers: { 'X-File-Name': 'case.docx' } })
  const join = (user: string) => viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'case.docx', collab: `ws://localhost:${PORT}/collab`, room: id, user, base: 0, editable: true, onSave: true }, { viewport: { width: 1400, height: 3000 } })
  const a = await join('Ann')
  const b = await join('Bob')
  for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
  await a.edit()
  await b.edit()
  /** the caret at the end of the line `word` */
  const after = (v: typeof a, word: string) =>
    v.page.evaluate((word) => {
      const root = document.querySelector<HTMLElement>('.de-pages')!
      const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
      for (let x = w.nextNode(); x; x = w.nextNode()) {
        const m = new RegExp(`(^|\\n)${word}(\\n|$)`).exec(x.textContent!)
        if (m) {
          root.focus()
          getSelection()!.collapse(x, m.index + m[1].length + word.length)
          return
        }
      }
      throw new Error(`no line ${word}`)
    }, word)
  // the last line of the first page
  await after(a, 'a14')
  await a.page.keyboard.type('one')
  // Bob adds two lines above: the line goes to the next page
  await after(b, 'q3')
  await b.page.keyboard.press('Enter')
  await b.page.keyboard.press('Enter')
  await a.page.waitForFunction(() => document.querySelectorAll('.de-page-inner [data-pa^="42.0.0."]').length > 0, null, { timeout: 20_000 })
  await a.page.waitForTimeout(500)
  await a.page.keyboard.type('two')
  await b.page.waitForFunction(() => document.querySelector('.de-pages')!.textContent!.includes('a14onetwo'), null, { timeout: 20_000 })
  // and takes them away again
  await b.page.keyboard.press('Backspace')
  await b.page.keyboard.press('Backspace')
  await a.page.waitForFunction(() => document.querySelectorAll('.de-page-inner [data-pa^="40.0.0."]').length > 0, null, { timeout: 20_000 })
  await a.page.waitForTimeout(500)
  await a.page.keyboard.type('three')
  await b.page.waitForFunction(() => document.querySelector('.de-pages')!.textContent!.includes('a14onetwothree'), null, { timeout: 20_000 })
  const table = (await docxBlocks((await a.save()).bytes)).find((x) => x.t === 'tbl') as Table
  expect(paraText(table.rows[0].cells[0].blocks[0] as Paragraph)).toContain('a13\na14onetwothree\na15\n')
  expect([...a.errors, ...b.errors]).toEqual([])
})

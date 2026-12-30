import { expect, test } from 'bun:test'
import { parasToDocx } from '../src/core/convert'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const field = (v: Viewer) => v.page.locator('.de-find input').first()
const count = (v: Viewer, text: string) => v.page.waitForFunction((t) => document.querySelector('.de-find-count')?.textContent === t, text)

test('DOCX: the first Enter of a new search selects the first match (#287)', async () => {
  const blob = await parasToDocx([
    { runs: [{ text: 'Start here' }] },
    { runs: [{ text: 'needle first' }] },
    { runs: [{ text: 'needle second' }] },
    { runs: [{ text: 'needle third' }] },
  ])
  const src = 'data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,' + Buffer.from(await blob.arrayBuffer()).toString('base64')
  const v = await viewer({ src, name: 'b.docx', editable: true })
  await v.selectText('Start here', 'end')
  await v.page.keyboard.press('ControlOrMeta+f')
  await field(v).fill('needle')
  await count(v, '1 / 3')
  for (const line of ['needle first', 'needle second', 'needle third', 'needle first']) {
    await field(v).press('Enter')
    // (the keyboard stays in the field: the match is marked, not selected in the page)
    await v.page.waitForFunction((t) => {
      const r = [...((CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights.get('de-find-cur') ?? [])][0]
      return r?.toString() === 'needle' && r.startContainer.textContent === t && !!document.activeElement?.closest('.de-find')
    }, line, { timeout: 4000 })
  }
  await field(v).fill('ir')
  await count(v, '1 / 2')
  await field(v).press('Shift+Enter')
  await count(v, '2 / 2')
  expect(v.errors).toEqual([])
})

test('XLSX: the first Enter of a new search selects the first match (#287)', async () => {
  const b64 = Buffer.from(await (await book({ sheets: [{ name: 'S', rows: rows([['start', 'needle', 'other', 'needle'], ['needle']]) }] })).arrayBuffer()).toString('base64')
  const src = 'data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,' + b64
  const v = await viewer({ src, name: 'b.xlsx', editable: true })
  await v.clickCell('A1')
  await v.page.keyboard.press('Control+h')
  await field(v).fill('needle')
  await count(v, '1 / 3')
  await field(v).press('Enter')
  await v.page.waitForTimeout(300)
  expect(await v.page.locator('.de-find-count').innerText()).toBe('1 / 3')
  await field(v).press('Enter')
  await count(v, '2 / 3')
  await field(v).press('Enter')
  await count(v, '3 / 3')
  await field(v).press('Enter')
  await count(v, '1 / 3')
  await field(v).fill('needl')
  await count(v, '1 / 3')
  await field(v).press('Shift+Enter')
  await count(v, '3 / 3')
  expect(v.errors).toEqual([])
})

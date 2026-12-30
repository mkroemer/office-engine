import { describe, expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const tbl = (...texts: string[]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${texts.map(() => '<w:gridCol w:w="3000"/>').join('')}</w:tblGrid><w:tr>${texts.map((t) => `<w:tc><w:tcPr/>${para(t)}</w:tc>`).join('')}</w:tr></w:tbl>`

async function open(body: string) {
  const blob = await bareDocx(body)
  const v: Viewer = await viewer({ editable: true, onSave: true }, { wait: false })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 't.docx' }), b64)
  await v.ready('docx')
  await v.page.locator('.de-pages table.de-tbl').first().waitFor()
  return v
}
const text = async (v: Viewer) => (await v.page.locator('.de-pages [data-pa]').allTextContents()).join('|').replace(/\u200b/g, '')
const tables = (v: Viewer) => v.page.locator('.de-pages table.de-tbl').count()

describe('the keys, in a document that a table begins and another ends', () => {
  const body = tbl('Left', 'Right') + para('Middle one') + para('Middle two') + tbl('Sign', 'Name') + para('')

  test('Ctrl+A and Delete empty it; typing over it; undo (#748)', async () => {
    const v = await open(body)
    await v.page.getByText('Middle one').click()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.press('Delete')
    await v.page.locator('.de-pages table.de-tbl').first().waitFor({ state: 'detached' })
    expect((await text(v)).replace(/\|/g, '')).toBe('')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.getByText('Sign').waitFor()
    expect(await tables(v)).toBe(2)
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.type('New')
    await v.page.getByText('New', { exact: true }).waitFor()
    expect(await tables(v)).toBe(0)
    expect((await text(v)).replace(/\|/g, '')).toBe('New')
  })

  test('Ctrl+A and bold: the tables too', async () => {
    const v = await open(body)
    await v.page.getByText('Middle one').click()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.press('ControlOrMeta+b')
    const bold = (t: string) => v.page.getByText(t, { exact: true }).evaluate((el) => getComputedStyle(el).fontWeight)
    await v.page.waitForTimeout(300)
    for (const t of ['Left', 'Name', 'Middle two']) expect(await bold(t)).toBe('700')
  })

  test('Enter at the start of the leading table, then Delete takes the paragraph away again (#771)', async () => {
    const v = await open(tbl('x') + para('z'))
    await v.page.getByText('x', { exact: true }).click()
    await v.page.keyboard.press('Home')
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.type('top')
    await v.page.getByText('top').waitFor()
    expect(await text(v)).toBe('top|x|z')
    for (let i = 0; i < 3; i++) await v.page.keyboard.press('Backspace')
    await v.page.keyboard.press('Delete')
    await v.page.getByText('top').waitFor({ state: 'detached' })
    await v.page.waitForTimeout(200)
    expect(await text(v)).toBe('x|z')
  })
})

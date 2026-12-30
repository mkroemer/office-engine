import { describe, expect, test } from 'bun:test'
import { book } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const text = 'a long text of many words that two narrow columns cannot hold on one line at all'
const rows = Array.from({ length: 5 }, (_, i) => `<row r="${i + 1}"><c r="B${i + 1}" t="inlineStr"><is><t>${text}</t></is></c></row>`).join('')

describe('Wrap text on merged cells (#726)', () => {
  test('is one step of Undo, and of Redo, for the format and every height', async () => {
    const merges = `<mergeCells count="5">${[1, 2, 3, 4, 5].map((r) => `<mergeCell ref="B${r}:C${r}"/>`).join('')}</mergeCells>`
    const blob = await book({ sheets: [{ name: 'S', rows, tail: merges }] })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'm.xlsx', editable: true, onSave: true })
    await v.page.locator('.de-cell').first().waitFor()
    const heights = () => v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-cell[aria-colindex="3"]')].slice(0, 5).map((e) => e.getBoundingClientRect().height))
    const before = await heights()
    await v.page.locator('.de-head-c[data-col="1"]').click()
    await v.btn('Wrap text').click()
    await v.page.waitForFunction(() => [...document.querySelectorAll('.de-cell[aria-colindex="3"]')].slice(0, 5).every((e) => e.getBoundingClientRect().height > 40))
    const wrapped = await heights()
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(500)
    expect(await heights()).toEqual(before)
    expect(await v.btn('Wrap text').getAttribute('aria-pressed')).toBe('false')
    await v.page.keyboard.press('ControlOrMeta+y')
    await v.page.waitForTimeout(500)
    expect(await heights()).toEqual(wrapped)
    expect(v.errors).toEqual([])
  })
})

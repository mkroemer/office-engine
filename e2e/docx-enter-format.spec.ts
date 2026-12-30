import { describe, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { bareDocx, para } from '../test/docx-builder'
import { docxBlocks, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const RICH = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:b/><w:color w:val="C00000"/><w:sz w:val="40"/>'

async function open(body: string) {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  await v.page.locator('.de-page [data-pa]').first().waitFor()
  return v
}

/** each paragraph shown: its text with how that looks */
const shown = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-page [data-pa]')].map((p) => {
      const s = [...p.querySelectorAll<HTMLElement>('span')].find((x) => x.textContent && !x.children.length)
      const c = getComputedStyle(s ?? p)
      return `${p.innerText.trim()}: ${[Number(c.fontWeight) > 500 && 'bold', c.fontStyle === 'italic' && 'italic', c.fontFamily.includes('Courier') && 'Courier', c.color === 'rgb(192, 0, 0)' && 'red'].filter(Boolean).join(' ')}`
    }),
  )
const saved = async (v: Viewer) => (await docxBlocks((await v.save()).bytes)).map((b) => (b as Paragraph).runs.map((r) => (r.t === 'text' ? `${r.text}: ${r.s.b ? 'bold ' : ''}${r.s.sz}` : r.t)).join('|'))

describe('the format of the text goes on (#343)', () => {
  test('Enter after formatted text, typed at once and after a while; the button shows it', async () => {
    const v = await open(`<w:p><w:r><w:rPr>${RICH}</w:rPr><w:t>Courier line</w:t></w:r></w:p>` + para('last'))
    await v.selectText('Courier line', 'end')
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.insertText('at once')
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(400)
    expect(await v.page.locator('button[title^="Bold"], button[aria-label^="Bold"]').first().getAttribute('aria-pressed')).toBe('true')
    await v.page.keyboard.insertText('later')
    await v.page.keyboard.press('ControlOrMeta+i')
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(400)
    // an input method: composed, then committed
    const cdp = await v.ctx.newCDPSession(v.page)
    await cdp.send('Input.imeSetComposition', { text: 'd', selectionStart: 1, selectionEnd: 1 })
    await v.page.waitForTimeout(100)
    await cdp.send('Input.insertText', { text: 'đ' })
    await v.page.waitForTimeout(400)
    expect(await shown(v)).toEqual(['Courier line: bold Courier red', 'at once: bold Courier red', 'later: bold Courier red', 'đ: bold italic Courier red', 'last: '])
    expect(await saved(v)).toEqual(['Courier line: bold 20', 'at once: bold 20', 'later: bold 20', 'đ: bold 20', 'last: 11'])
    expect(v.errors).toEqual([])
  })

  test('all of the text deleted: what is typed then has its format; undo brings it back', async () => {
    const v = await open(`<w:p><w:r><w:rPr>${RICH}</w:rPr><w:t>abc</w:t></w:r></w:p>` + para('last'))
    await v.selectText('abc', 'end')
    for (let i = 0; i < 3; i++) await v.page.keyboard.press('Backspace')
    await v.page.waitForTimeout(400)
    const height = await v.page.locator('[data-pa="0"]').evaluate((p) => p.getBoundingClientRect().height)
    await v.page.keyboard.insertText('new')
    await v.page.waitForTimeout(300)
    // (the empty line was as high as the text is)
    expect(Math.abs((await v.page.locator('[data-pa="0"]').evaluate((p) => p.getBoundingClientRect().height)) - height)).toBeLessThan(2)
    expect(await shown(v)).toEqual(['new: bold Courier red', 'last: '])
    for (let i = 0; i < 2; i++) await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect((await shown(v))[1]).toBe('last: ')
    for (let i = 0; i < 3; i++) await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect(await shown(v)).toEqual(['abc: bold Courier red', 'last: '])
  })
})

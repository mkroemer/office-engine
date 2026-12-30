/** The format chosen at the caret stays when the letter typed with it is taken back (#745) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { docxParas, runsOf, useBrowser, viewer } from './harness'

useBrowser()

const open = async (body: string) => {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1400, height: 800 } })
}

test('Bold, a letter, Backspace, a word: the word is bold, the button says so; the caret moved away and back: not (#745)', async () => {
  const v = await open(para('Result:'))
  const looks = () => v.page.evaluate(() => [...document.querySelectorAll('.de-page-inner [data-pa] [data-o]')].map((e) => `${e.textContent}:${getComputedStyle(e).fontWeight}`))
  const pressed = async (want: string) => v.page.waitForFunction((w) => document.querySelector('button[aria-label^="Bold"], button[title^="Bold"]')?.getAttribute('aria-pressed') === w, want)
  await v.selectText('Result:', 'end')
  await v.page.keyboard.type(' ')
  await v.page.keyboard.press('ControlOrMeta+b')
  await v.page.keyboard.type('x')
  await v.page.keyboard.press('Backspace')
  await pressed('true')
  await v.page.waitForTimeout(400)
  await pressed('true')
  await v.page.keyboard.type('pai')
  // letters made with a Backspace, one key right after the other
  await v.page.keyboard.type('d')
  await v.page.keyboard.press('Backspace')
  await v.page.keyboard.insertText('đ')
  expect(await looks()).toEqual(['Result: :400', 'paiđ:700'])
  // with an input method
  await v.page.keyboard.press(process.platform === 'darwin' ? 'Alt+Backspace' : 'Control+Backspace')
  const cdp = await v.ctx.newCDPSession(v.page)
  for (const text of ['d', 'đ']) {
    await cdp.send('Input.imeSetComposition', { text, selectionStart: 1, selectionEnd: 1 })
    await v.page.waitForTimeout(60)
  }
  await cdp.send('Input.insertText', { text: 'đ' })
  await v.page.waitForTimeout(200)
  expect(await looks()).toEqual(['Result: :400', 'đ:700'])
  expect(runsOf((await docxParas((await v.save()).bytes))[0]).map((r) => [r.text, !!r.s.b])).toEqual([['Result: ', false], ['đ', true]])
  await v.page.keyboard.press('Backspace')
  await pressed('true')
  await v.page.keyboard.press('ArrowLeft')
  await pressed('false')
  await v.page.keyboard.press('ArrowRight')
  await v.page.waitForTimeout(100)
  await v.page.keyboard.type('n')
  expect(await looks()).toEqual(['Result: n:400'])
  expect(v.errors).toEqual([])
})

/** What a document changes as it is typed on the page: addresses to links, quotes, dashes and signs (#868) */
import { expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { bareDocx, para } from '../test/docx-builder'
import { docxParas, runsOf, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (params = {}, body = para('') + para('last')) => {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true, ...params }, { viewport: { width: 1400, height: 800 } })
  await v.page.locator('[data-pa="0"]').click()
  return v
}
/** the text of each paragraph shown, links in brackets */
const shown = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll('.de-page-inner [data-pa]')].map((p) => [...p.querySelectorAll<HTMLElement>('[data-o]')].filter((s) => !s.hasAttribute('data-empty')).map((s) => (getComputedStyle(s).textDecorationLine === 'underline' ? `[${s.textContent}]` : s.textContent)).join('')),
  )
const until = async (v: Viewer, want: string[]) => {
  for (let i = 0; i < 40 && JSON.stringify(await shown(v)) !== JSON.stringify(want); i++) await v.page.waitForTimeout(50)
  expect(await shown(v)).toEqual(want)
}
const saved = async (v: Viewer) => (await docxParas((await v.save()).bytes)).map((p: Paragraph) => runsOf(p).map((r) => (r.href ? `[${r.text}](${r.href})` : r.text)).join(''))

test('an address is a link at the space, Enter and Shift+Enter after it; typing goes on beside it; Undo gives the text back', async () => {
  const v = await open()
  await v.page.keyboard.type('https://example.com is a page, www.example.org')
  await v.page.keyboard.press('Shift+Enter')
  await v.page.keyboard.type('mail ann@example.org')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('next')
  await until(v, ['[https://example.com] is a page, [www.example.org]\nmail [ann@example.org]', 'next', 'last'])
  expect(await saved(v)).toEqual(['[https://example.com](https://example.com) is a page, [www.example.org](https://www.example.org)\nmail [ann@example.org](mailto:ann@example.org)', 'next', 'last'])
  // a step of its own
  await v.page.keyboard.type(' b@example.org')
  await v.page.keyboard.press('Space')
  await v.page.waitForTimeout(300)
  await until(v, ['[https://example.com] is a page, [www.example.org]\nmail [ann@example.org]', 'next [b@example.org] ', 'last'])
  await v.page.keyboard.press('ControlOrMeta+z')
  await until(v, ['[https://example.com] is a page, [www.example.org]\nmail [ann@example.org]', 'next b@example.org ', 'last'])
  await v.page.keyboard.type('x')
  await v.page.waitForTimeout(300)
  await until(v, ['[https://example.com] is a page, [www.example.org]\nmail [ann@example.org]', 'next b@example.org x', 'last'])
  expect(v.errors).toEqual([])
})

test('with an input method: the word it commits, the next one composed at once', async () => {
  const v = await open()
  const cdp = await v.ctx.newCDPSession(v.page)
  const compose = async (...steps: string[]) => {
    for (const text of steps.slice(0, -1)) await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length })
    await cdp.send('Input.insertText', { text: steps.at(-1)! })
  }
  await compose('https://example.co', 'https://example.com')
  await v.page.keyboard.press('Space')
  await compose('l', 'la', 'là')
  await v.page.keyboard.press('Space')
  await compose('www.example.or', 'www.example.org ')
  await compose('tr', 'trang')
  await until(v, ['[https://example.com] là [www.example.org] trang', 'last'])
  expect(await saved(v)).toEqual(['[https://example.com](https://example.com) là [www.example.org](https://www.example.org) trang', 'last'])
  expect(v.errors).toEqual([])
})

test('no word is lost whose composition begins while the address before it becomes a link', async () => {
  const v = await open()
  const cdp = await v.ctx.newCDPSession(v.page)
  const want: string[] = []
  for (let i = 0; i < 8; i++) {
    await cdp.send('Input.insertText', { text: `www.example${i}.org` })
    await v.page.keyboard.press('Space')
    for (const text of ['l', 'la']) await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length })
    await cdp.send('Input.insertText', { text: 'là' })
    await v.page.keyboard.press('Space')
    want.push(`[www.example${i}.org] là `)
  }
  await until(v, [want.join(''), 'last'])
  expect(v.errors).toEqual([])
})

test('quotes, dashes and signs change with the option only, in the language of the document', async () => {
  const typed = `"it's" one -- two (c) a...b 1/2 x`
  const off = await open()
  await off.page.keyboard.type(typed)
  await until(off, [typed, 'last'])
  const v = await open({ autoFormat: 'typography' })
  await v.page.keyboard.type(typed + ' https://e.example ')
  await until(v, ['“it’s” one – two © a…b ½ x https://e.example ', 'last'])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.keyboard.type('"')
  await v.page.keyboard.press('ControlOrMeta+z')
  await until(v, ['“it’s” one – two © a…b ½ "', 'last'])
  const de = await open({ autoFormat: 'typography', locale: 'de-DE' })
  await de.page.keyboard.type('"gut"')
  await until(de, ['„gut“', 'last'])
  expect([...off.errors, ...v.errors, ...de.errors]).toEqual([])
})

test('the focus stays in a field outside that is typed in next', async () => {
  const v = await open()
  await v.page.evaluate(() => document.body.append(Object.assign(document.createElement('input'), { id: 'host', style: 'position:fixed;bottom:0;left:0;z-index:99' })))
  await v.page.evaluate(() => {
    document.addEventListener('keyup', () => document.getElementById('host')!.focus(), { once: true })
  })
  await v.page.keyboard.insertText('https://e.example')
  await v.page.keyboard.press('Space')
  await v.page.keyboard.type('host')
  await until(v, ['[https://e.example] ', 'last'])
  expect(await v.page.locator('#host').inputValue()).toBe('host')
})

test('the punctuation of other scripts, and a quote behind an address', async () => {
  const v = await open({ autoFormat: 'links typography' })
  const cdp = await v.ctx.newCDPSession(v.page)
  await v.page.keyboard.type('"www.e.example" ("https://e.example") ')
  // (as an input method commits it)
  await cdp.send('Input.insertText', { text: '「https://f.example」' })
  await cdp.send('Input.insertText', { text: 'www.g.example。' })
  await v.page.keyboard.press('Enter')
  await until(v, ['“[www.e.example]” (“[https://e.example]”) 「[https://f.example]」[www.g.example]。', '', 'last'])
  expect((await saved(v))[0]).toBe('“[www.e.example](https://www.e.example)” (“[https://e.example](https://e.example)”) 「[https://f.example](https://f.example)」[www.g.example](https://www.g.example)。')
  expect(v.errors).toEqual([])
})

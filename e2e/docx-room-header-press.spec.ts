/** In a room, a press on a header's picture leaves the text without a caret, and what somebody else types brings none back (#1132) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { bareDocx, para, wordPart } from '../test/docx-builder'
import { picture, redBlue } from '../test/shapes-fixtures'
import { useBrowser, viewer } from './harness'

useBrowser()

const PORT = 22_000 + Math.floor(Math.random() * 1000)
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
    await Bun.sleep(100)
  }
  throw new Error('no collaboration server')
})
afterAll(() => server?.kill())

async function file() {
  const { files, rels, types } = await redBlue()
  const rel = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`
  return bareDocx(['First line', ...Array.from({ length: 120 }, (_, i) => `filler ${i}`)].map((t) => para(t)).join(''), {
    sectPr: '<w:headerReference w:type="default" r:id="h1"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="2880" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>',
    files: { ...files, 'word/h1.xml': wordPart('hdr', `<w:p>${picture()}</w:p>`), 'word/_rels/h1.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rImg', 'image', 'media/rb.png')}</Relationships>` },
    rels: rels + rel('h1', 'header', 'h1.xml'),
    types,
  })
}

test("somebody types after a press on the header's picture: keys still change nothing, near or far from the start", async () => {
  const id = `r${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: await file(), headers: { 'X-File-Name': 'a.docx' } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'a.docx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true, onSave: true })
    await v.page.locator('.de-collab-live').waitFor()
    return v
  }
  const [ann, bob] = [await join('Ann'), await join('Bob')]
  const has = (text: string) => ann.page.waitForFunction((t) => document.querySelector('.de-pages')!.textContent!.includes(t), text)
  const keys = async () => {
    for (const key of ['Delete', 'Backspace', 'q', 'Enter']) await ann.page.keyboard.press(key)
    await ann.page.waitForTimeout(300)
  }
  const top = () => ann.page.locator('.de-scroll').evaluate((el) => el.scrollTop)
  const press = async () => {
    await ann.page.locator('.de-hf img').first().click({ force: true })
    await ann.page.waitForTimeout(100)
  }

  await bob.selectText('filler 3', 'end')
  await press()
  await bob.page.keyboard.type('A')
  await has('filler 3A')
  await keys()
  expect((await ann.page.locator('.de-page-body .de-p').allInnerTexts()).slice(0, 2)).toEqual(['First line', 'filler 0'])
  // scrolled away: the view stays where it is as well
  await press()
  await ann.page.locator('.de-scroll').evaluate((el) => el.scrollTo(0, el.scrollHeight))
  await ann.page.waitForTimeout(300)
  const was = await top()
  await bob.page.keyboard.type('B')
  await bob.page.waitForTimeout(500)
  await keys()
  expect(Math.abs((await top()) - was)).toBeLessThan(3)
  await ann.page.locator('.de-scroll').evaluate((el) => el.scrollTo(0, 0))
  await has('filler 3AB')
  expect((await ann.page.locator('.de-page-body .de-p').allInnerTexts()).slice(0, 5)).toEqual(['First line', 'filler 0', 'filler 1', 'filler 2', 'filler 3AB'])
  // a click in the text, and it is typed in again
  await ann.selectText('First line', 'end')
  await ann.page.keyboard.type('!')
  await has('First line!')
  await bob.page.waitForFunction(() => document.querySelector('.de-pages')!.textContent!.includes('First line!'))
  expect([ann.errors, bob.errors]).toEqual([[], []])
})

/** The number of words in the status line: none before it is counted, and it goes on while someone types (#866) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const open = async (body: string) => {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  return viewer(
    { src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true },
    {
      setup: async (v) => {
        // every text the status line has had
        await v.page.addInitScript(() => {
          const said: string[] = ((window as unknown as { __said: string[] }).__said = [])
          new MutationObserver(() => {
            const t = document.querySelector('.de-bar .de-status')?.textContent
            if (t && t !== said.at(-1)) said.push(t)
          }).observe(document, { subtree: true, childList: true, characterData: true })
        })
      },
    },
  )
}
const counted = (n: string) => (document.querySelector('.de-bar .de-status')?.textContent ?? '').endsWith(` ${n}`)

test('no number of words is said before the words are counted, and it is there as soon as the document is loaded (#866)', async () => {
  const v = await open(Array.from({ length: 400 }, (_, i) => para(`one two three four five six n${i}`)).join(''))
  await v.page.waitForFunction(counted, '2,800 words')
  const said = await v.page.evaluate(() => (window as unknown as { __said: string[] }).__said)
  expect(said.filter((t) => /\b0 words/.test(t))).toEqual([])
  // (the first text that is not "loading…" has it)
  expect(said.find((t) => !t.includes('loading'))).toMatch(/2,800 words$/)
  expect(v.errors).toEqual([])
})

test('the number goes on while someone types without a pause (#866)', async () => {
  const v = await open(para('one two') + para('three'))
  await v.page.waitForFunction(counted, '3 words')
  await v.selectText('three', 'end')
  // (a word about every 0.2 s, each key well inside the wait after the last change)
  const start = Date.now()
  let seen = 0
  while (!seen && Date.now() - start < 10_000) {
    await v.page.keyboard.type(' ab', { delay: 60 })
    if (!(await v.page.evaluate(counted, '3 words'))) seen = Date.now() - start
  }
  expect(seen).toBeGreaterThan(0)
  // then the number at the pause
  const typed = await v.page.evaluate(() => document.querySelector('.de-page')!.textContent!.split(' ab').length - 1)
  await v.page.waitForFunction(counted, `${typed + 3} words`)
  expect(v.errors).toEqual([])
})

test('a document without words says 0 words', async () => {
  const v = await open(para(''))
  await v.page.waitForFunction(counted, '0 words')
  expect(v.errors).toEqual([])
})

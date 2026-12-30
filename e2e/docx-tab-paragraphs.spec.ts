/** The Tab key over selected paragraphs (#636) */
import { expect, test } from 'bun:test'
import { bareDocx, para, table } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const serve = async (body: string, params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true, ...params }, { viewport: { width: 1400, height: 800 } })
}
/** selects from the start of the text `a` to the end of the text `b` */
const select = async (v: Viewer, a: string, b: string, root = '.de-pages') => {
  await v.page.evaluate(
    ([a, b, sel]) => {
      const el = document.querySelector<HTMLElement>(sel)!
      const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
      const at: Record<string, Node> = {}
      for (let n = walker.nextNode(); n; n = walker.nextNode()) for (const t of [a, b]) if (n.textContent === t) at[t] = n
      el.focus()
      getSelection()!.setBaseAndExtent(at[a], 0, at[b], b.length)
    },
    [a, b, root] as const,
  )
  await v.page.waitForTimeout(150)
}
const press = async (v: Viewer, key: string) => {
  await v.page.keyboard.press(key)
  await v.page.waitForTimeout(200)
}
const saved = async (v: Viewer) => (await docxParas((await v.save()).bytes)).map((p) => `${paraText(p)} ${p.ps.indL ?? 0}`)

test('Tab indents the paragraphs selected, Shift+Tab takes it back, Undo too', async () => {
  const v = await serve(['Start', 'First paragraph', 'Second paragraph', 'Third paragraph', 'End'].map((t) => para(t)).join(''))
  await select(v, 'First paragraph', 'Third paragraph')
  await press(v, 'Tab')
  await press(v, 'Tab')
  await press(v, 'Shift+Tab')
  // (the selection is still there)
  expect((await v.page.evaluate(() => getSelection()!.toString())).split(/\n+/)).toEqual(['First paragraph', 'Second paragraph', 'Third paragraph'])
  expect(await saved(v)).toEqual(['Start 0', 'First paragraph 36', 'Second paragraph 36', 'Third paragraph 36', 'End 0'])
  for (let i = 0; i < 3; i++) await press(v, 'ControlOrMeta+z')
  expect(await saved(v)).toEqual(['Start 0', 'First paragraph 0', 'Second paragraph 0', 'Third paragraph 0', 'End 0'])

  // the caret, or a part of a line: a tab character
  await v.selectText('Second', 'end')
  await press(v, 'Tab')
  await v.selectText('Third')
  await press(v, 'Tab')
  expect((await saved(v)).slice(2, 4)).toEqual(['Second\t paragraph 0', '\t paragraph 0'])
  expect(v.errors).toEqual([])
})

test('all of a document with a table, a view that is read only: nothing goes', async () => {
  const body = para('Above') + table([['a']]) + para('Below')
  const v = await serve(body)
  await v.selectText('Above', 'start')
  await press(v, 'ControlOrMeta+a')
  await press(v, 'Tab')
  expect(await v.page.locator('.de-page-inner [data-pa]').allInnerTexts()).toEqual(['Above', 'a', 'Below'])
  const w = await serve(body, { editable: false })
  await select(w, 'Above', 'Above')
  await press(w, 'Tab')
  expect(await w.pagesText()).toContain('Above')
  expect([...v.errors, ...w.errors]).toEqual([])
})

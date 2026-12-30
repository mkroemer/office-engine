/** the fill handle over names of days and months, quarters and month ends (#363) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (cells: string[], opts: Parameters<typeof viewer>[1] = {}, props = {}) => {
  const b64 = Buffer.from(await (await book({ sheets: [{ name: 'S', rows: rows([cells]) }] })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'b.xlsx', editable: true, ...props }, opts)
}
const drag = async (v: Viewer, to: string) => {
  const h = (await v.page.locator('.de-fill-handle').first().boundingBox())!
  const end = await v.cellPoint(to)
  await v.page.mouse.move(h.x + h.width / 2, h.y + h.height / 2)
  await v.page.mouse.down()
  await v.page.mouse.move(end.x, end.y, { steps: 6 })
  await v.page.mouse.up()
}

test('one drag over three columns; "Copy cells" of the tag, and Undo', async () => {
  const v = await open(['Mon', 'Q4', '1st'])
  await v.selectRange('A1', 'C1')
  await drag(v, 'C4')
  await v.waitShown('C4', '4th')
  for (const [ref, text] of [['A2', 'Tue'], ['A4', 'Thu'], ['B2', 'Q1'], ['B4', 'Q3'], ['C2', '2nd']]) await v.waitShown(ref, text)
  const tag = v.page.locator('.de-fill-tag')
  await tag.focus()
  await v.page.keyboard.press('Enter')
  await v.page.getByRole('menuitem', { name: 'Copy cells' }).click()
  await v.waitShown('A4', 'Mon')
  await v.waitShown('B4', 'Q4')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.waitShown('A2', '')
  expect(v.errors).toEqual([])
})

test('names of the language of `locale`, or of the browser', async () => {
  for (const [opts, props] of [[{}, { locale: 'de-DE' }], [{ locale: 'de-DE' }, {}]]) {
    const v = await open(['Mai', 'Montag'], opts, props)
    await v.selectRange('A1', 'B1')
    await drag(v, 'B3')
    await v.waitShown('B3', 'Mittwoch')
    await v.waitShown('A2', 'Jun')
    await v.ctx.close()
  }
})

/** What a cell holds goes with it, as the grid does it: Ctrl+C, Ctrl+V of a selection with empty cells, repeated into a larger selection, and Delete of a cell with a link (#618, #619, #621). */
import { describe, expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

async function open() {
  const blob = await book({
    sheets: [
      {
        name: 'S',
        rows: rows([['Plan', null, null, 'd1', 'keep'], [null, null, null, 'd2', 'keep'], [null, null, null, 'd3', 'keep'], ['end', null, null, 'd4'], [], [], ['g1'], ['g2'], ['g3'], ['g4']]),
        tail: '<hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks>',
      },
    ],
    parts: { 'xl/worksheets/_rels/sheet1.xml.rels': `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/hyperlink" Target="https://plan.test/" TargetMode="External"/></Relationships>` },
  })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'holds.xlsx', editable: true }, { setup: async (v) => void (await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])) })
}

describe('xlsx: what a cell holds goes with it', () => {
  test('a selection that goes past the data empties what it is pasted on, and repeats with its empty cells', async () => {
    const v = await open()
    // (the last row of the sheet is 10: the clip writes out A9 and A10 only)
    await v.selectRange('A9', 'A12')
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.clickCell('D1')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.waitShown('D1', 'g3')
    await v.waitShown('D3', '')
    expect(await v.shown('D2')).toBe('g4')
    expect(await v.shown('D4')).toBe('')
    // into a selection that holds it twice: the empty cells are repeated with it
    await v.selectRange('F1', 'F8')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.waitShown('F5', 'g3')
    await v.waitShown('F3', '')
    expect(await v.shown('F6')).toBe('g4')
    expect(await v.shown('F7')).toBe('')
    expect(v.errors).toEqual([])
  })

  test('one cell into a selection of several: each gets its link; Delete takes it', async () => {
    const v = await open()
    await v.clickCell('A1')
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.selectRange('B1', 'C2')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.waitShown('C2', 'Plan')
    const card = v.page.locator('.de-linkcard a')
    await v.clickCell('C2')
    expect(await card.getAttribute('href')).toBe('https://plan.test/')
    await v.page.keyboard.press('Escape')
    await v.selectRange('B1', 'C2')
    await v.page.keyboard.press('Delete')
    await v.waitShown('C2', '')
    await v.clickCell('C2')
    // (the links of a cell come a moment after it is selected: A1's card says they are in)
    await v.clickCell('A1')
    await card.waitFor()
    await v.page.keyboard.press('Escape')
    await v.clickCell('B1')
    await card.waitFor({ state: 'detached' })
    await v.page.waitForTimeout(300)
    expect(await card.count()).toBe(0)
    expect(v.errors).toEqual([])
  })
})

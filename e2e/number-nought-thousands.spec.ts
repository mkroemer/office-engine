/** 0.250 typed where the decimal sign is a comma is not 250: the cell keeps the text, a margin what it was (#1281) */
import { expect, test } from 'bun:test'
import { useBrowser, viewer } from './harness'

useBrowser()

test('vi-VN: 0.250 stays at the left of the cell, 0,250 and 1.250 are numbers', async () => {
  const v = await viewer({ src: 'samples/sample.xlsx', editable: true, locale: 'vi-VN' })
  await v.page.locator('.de-ebar').first().waitFor()
  for (const [ref, typed, shown] of [['J10', '0.250', '0.250'], ['J11', '0,250', '0,25'], ['J12', '1.250', '1.250'], ['J13', '=SUM(J10:J12)', '1250,25']]) {
    await v.typeCell(ref, typed)
    await v.waitShown(ref, shown)
  }
  // (a text begins at the left of its cell, a number ends at the right)
  const left = async (ref: string) => {
    const p = await v.cellPoint(ref)
    return v.page.evaluate(({ x, y }) => {
      const cell = document.elementsFromPoint(x, y).find((el) => el.closest('.de-cell'))!.closest('.de-cell')!
      const text = document.createRange()
      text.selectNodeContents(cell)
      const [a, b] = [cell.getBoundingClientRect(), text.getBoundingClientRect()]
      return b.left - a.left < a.right - b.right
    }, p)
  }
  expect([await left('J10'), await left('J11'), await left('J12')]).toEqual([true, false, false])
  expect(await v.formula('J10')).toBe('0.250')
  expect(v.errors).toEqual([])
})

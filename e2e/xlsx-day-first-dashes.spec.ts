/** 05-12-2026 typed with vi-VN is 5 December 2026, and =B2+7 is a week later (#1289) */
import { expect, test } from 'bun:test'
import { useBrowser, viewer } from './harness'

useBrowser()

test('vi-VN: a date with dashes is the day a date with slashes is; 5-12 stays text', async () => {
  const v = await viewer({ src: 'samples/sample.xlsx', editable: true, locale: 'vi-VN' })
  await v.page.locator('.de-ebar').first().waitFor()
  for (const [ref, typed, shown] of [['J10', '05-12-2026', '5/12/2026'], ['K10', '=J10+7', '12/12/2026'], ['J11', '05/12/2026', '5/12/2026'], ['K11', '=J11+7', '12/12/2026'], ['J12', '5-12', '5-12'], ['J13', '=J10=J11', 'TRUE']]) {
    await v.typeCell(ref, typed)
    await v.waitShown(ref, shown)
  }
  expect(v.errors).toEqual([])
})

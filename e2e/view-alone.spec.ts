/** The views on their own, in a box of the host's as `docs/api.md` has it: as high as the box, and scrolled in it */
import { expect, test } from 'bun:test'
import { useBrowser, viewer } from './harness'

useBrowser()

for (const file of ['sample.docx', 'sample.xlsx', 'sample.pptx', 'sample.pdf'])
  test(`${file}: the view is as high as its box and scrolls in it`, async () => {
    const v = await viewer({ file: `samples/${file}` }, { page: 'view.html' })
    const shown = v.page.locator('.de-page-inner, .de-sheet-text, .de-slide, .de-pdf-page, .de-grid, canvas').first()
    await shown.waitFor()
    await v.page.waitForTimeout(500)
    const look = () =>
      v.page.evaluate(() => {
        const root = document.querySelector('.de-root')!
        const tops = [...root.querySelectorAll('*')].filter((e) => e.scrollTop > 0).length
        return { box: root.clientHeight, view: root.firstElementChild!.getBoundingClientRect().height, tops }
      })
    expect(await look()).toEqual({ box: 600, view: 600, tops: 0 })
    const b = (await v.page.locator('.de-root').boundingBox())!
    await v.page.mouse.move(b.x + b.width / 2, b.y + b.height / 2)
    await v.page.mouse.wheel(0, 300)
    await v.page.waitForTimeout(300)
    expect((await look()).tops).toBeGreaterThan(0)
    expect(v.errors).toEqual([])
  })

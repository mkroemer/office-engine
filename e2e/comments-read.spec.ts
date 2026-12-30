import { describe, expect, test } from 'bun:test'
import { classicDeck, commentDocx, HYPHEN_AND_ARROW } from '../test/comments-read-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

/** opens a file made here in the editor, with its comments shown */
async function withPanel(b: Blob, type: string) {
  const body = Buffer.from(await b.arrayBuffer())
  const v = await viewer({ src: `gen/a.${type}`, name: `a.${type}`, editable: true }, { setup: (v) => v.page.route(`**/gen/a.${type}`, (r) => r.fulfill({ body })) })
  await v.page.locator('[data-testid="de-comments-toggle"]').click()
  await v.page.locator('.de-cm-panel .de-cm-card[data-thread]').first().waitFor()
  return v
}

describe('#353 comments as the file has them', () => {
  test('a classic PowerPoint comment that answers another is in its thread, one pin for both', async () => {
    const v = await withPanel(await classicDeck([{ text: 'old one', idx: 1, at: [600, 600] }, { text: 'I answer old one', idx: 1, author: 2, answers: [1, 1], at: [600, 600] }]), 'pptx')
    expect(await v.page.locator('.de-cm-panel .de-cm-card[data-thread]').count()).toBe(1)
    expect(await v.page.locator('.de-cm-panel .de-cm-text').allInnerTexts()).toEqual(['old one', 'I answer old one'])
    expect(await v.page.locator('.de-cm-pin').count()).toBe(1)
    expect(v.errors).toEqual([])
  })

  test('hyphens and symbols of a Word comment are read', async () => {
    const v = await withPanel(await commentDocx(HYPHEN_AND_ARROW), 'docx')
    expect(await v.page.locator('.de-cm-panel .de-cm-text').first().innerText()).toBe('non\u2011stop ➔ link')
    expect(v.errors).toEqual([])
  })
})

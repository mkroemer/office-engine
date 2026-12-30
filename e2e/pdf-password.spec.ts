/** The password of a protected file, asked for again after its dialog was closed (#891). */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { lockedPdf } from '../test/pdf-builder'
import { SAMPLES, useBrowser, viewer } from './harness'

/** the password of the fixtures in test/fixtures/encrypted */
const PASSWORD = 'Password1234_'

useBrowser()

const open = () => viewer({ src: 'gen/locked.pdf' }, { wait: false, setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body: Buffer.from(lockedPdf('secret')) })) })
const focused = (v: Awaited<ReturnType<typeof open>>) => v.page.evaluate(() => (document.activeElement as HTMLInputElement | null)?.type)

describe('a protected file whose password dialog was closed (#891)', () => {
  test('PDF: a button shows the dialog again, the field has the keyboard, a wrong password asks again', async () => {
    for (const close of ['Escape', 'beside'] as const) {
      const v = await open()
      await v.page.locator('.de-dialog input').waitFor()
      if (close === 'Escape') await v.page.keyboard.press('Escape')
      else await v.page.locator('.de-dialog-back').click({ position: { x: 5, y: 5 } })
      await v.page.locator('.de-error', { hasText: 'protected by a password' }).waitFor()
      // the keyboard is on the button: Enter shows the dialog again
      await v.page.waitForFunction(() => document.activeElement?.textContent === 'Enter password')
      await v.page.locator('.de-error button', { hasText: 'Enter password' }).click()
      await v.page.locator('.de-dialog input').waitFor()
      expect(await focused(v)).toBe('password')
      await v.page.keyboard.type('wrong')
      await v.page.keyboard.press('Enter')
      await v.page.locator('.de-dialog', { hasText: 'is not this PDF’s' }).waitFor()
      // closed again: the button is there again
      await v.page.keyboard.press('Escape')
      await v.page.locator('.de-error button').click()
      await v.page.keyboard.type('secret')
      await v.page.keyboard.press('Enter')
      await v.page.locator('.textLayer span', { hasText: 'Unlocked' }).waitFor()
      expect(v.errors).toEqual([])
      await v.ctx.close()
    }
  })

  test('an Office file: the same button, and it opens', async () => {
    const bytes = readFileSync(`${SAMPLES}/../../../test/fixtures/encrypted/standard-aes128.docx`)
    const v = await viewer({ src: 'gen/locked.docx' }, { wait: false, setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body: bytes })) })
    await v.page.locator('.de-dialog input').waitFor()
    await v.page.keyboard.press('Escape')
    await v.page.waitForFunction(() => document.activeElement?.textContent === 'Enter password')
    await v.page.keyboard.press('Enter')
    await v.page.locator('.de-dialog input').waitFor()
    expect(await focused(v)).toBe('password')
    await v.page.keyboard.type(PASSWORD)
    await v.page.keyboard.press('Enter')
    await v.page.locator('.de-page-inner').first().waitFor()
  })

  test('useDocument’s retry() leaves a document that is open as it is', async () => {
    const v = await viewer({ file: 'samples/sample.docx' }, { wait: false, page: 'view.html' })
    await v.page.locator('.de-page-inner').first().waitFor()
    const same = await v.page.evaluate(async () => {
      const w = window as unknown as { __client: unknown; __retry: () => void }
      const before = w.__client
      w.__retry()
      await new Promise((r) => setTimeout(r, 1000))
      return !!before && w.__client === before
    })
    expect(same).toBe(true)
  })
})

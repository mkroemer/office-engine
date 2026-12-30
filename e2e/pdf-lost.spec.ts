/** A PDF file read in parts whose parts stop coming (#838): asked for again, said, never waited for in silence. */
import { describe, expect, test } from 'bun:test'
import { linesPdf } from '../test/pdf-builder'
import { useBrowser, viewer, type Viewer } from './harness'
import { serve, type Served } from './pdf-server'

useBrowser()

const BYTES = linesPdf(150, 25_000)
const file = (mode: Served['mode'] = 'ok'): Served => ({ bytes: BYTES, mode, asked: 0, etag: '"one"', modified: 'Mon, 01 Jan 2024 00:00:00 GMT' })
const open = (served: Served) => viewer({ src: 'gen/long.pdf', controller: 1 }, { wait: false, setup: (v) => serve(v, served) })
const text = (v: Viewer, n: number) => v.page.locator(`.de-pdf-page[data-page="${n}"] .textLayer span`, { hasText: `First line of page ${n}` })
const goto = (v: Viewer, n: number) => v.page.evaluate((n) => window.__ctl.gotoPage(n), n)
const lost = (v: Viewer, words: string) => v.page.locator('.de-pdf-lost', { hasText: words }).first()

/**
 * A server that answers as `mode` says for the middle of the file (from the first request on, as pdf.js reads ahead: what
 * it has is not asked for again), and the rest as it should: page 1 is shown, page 91 waits.
 */
async function cut(mode: Served['mode'], middle = true) {
  const served: Served = { ...file(mode), ...(middle ? { only: { from: 512 * 1024, to: 512 * 1024 } } : { only: { from: 1, to: 0 } }) }
  const v = await open(served)
  if (middle) await text(v, 1).waitFor()
  return { v, served }
}

describe('a part of a PDF file that does not come (#838)', () => {
  test('while the file opens: said instead of the spinner, with a button that asks again', async () => {
    const { v, served } = await cut('drop', false)
    await v.page.locator('.de-center .de-error', { hasText: 'the connection failed' }).waitFor({ timeout: 20_000 })
    expect(await v.page.locator('.de-spinner').count()).toBe(0)
    served.mode = 'ok'
    await v.page.locator('.de-error button', { hasText: 'Try again' }).click()
    await text(v, 1).waitFor()
  })

  test('a short loss passes by itself', async () => {
    const { v, served } = await cut('drop', false)
    await v.page.waitForTimeout(2500)
    served.mode = 'ok'
    await text(v, 1).waitFor({ timeout: 15_000 })
    expect(await v.page.locator('.de-error').count()).toBe(0)
  })

  test('the page that waits says so; asking is bounded; the network back loads it, as does a scroll to it', async () => {
    for (const back of ['online', 'scroll'] as const) {
      const { v, served } = await cut('drop')
      await goto(v, 91)
      await lost(v, 'the connection failed').waitFor({ timeout: 20_000 })
      // the message and its button are in view on a page taller than the view, also scrolled down on it
      for (const down of [0, 500]) {
        await v.page.locator('.de-pdf').evaluate((el, down) => (el.scrollTop += down), down)
        const button = (await v.page.locator('.de-pdf-page[data-page="91"] .de-pdf-lost button').boundingBox())!
        expect(button.y).toBeGreaterThan(40)
        expect(button.y + button.height).toBeLessThan(1000)
      }
      const asked = served.asked
      await v.page.waitForTimeout(3500)
      expect(served.asked).toBe(asked)
      served.mode = 'ok'
      if (back === 'online') await v.page.evaluate(() => window.dispatchEvent(new Event('online')))
      else {
        await goto(v, 1)
        await text(v, 1).waitFor()
        await goto(v, 91)
      }
      await text(v, 91).waitFor()
      expect(await v.page.locator('.de-pdf-lost').count()).toBe(0)
      await v.ctx.close()
    }
  })

  for (const [mode, words] of [
    [401, 'the server refused access'],
    [404, 'no longer on the server'],
    [416, 'has changed on the server'],
    [500, 'the server reported an error'],
  ] as const)
    test(`HTTP ${mode}: said on the page, and Try again loads it once the server answers`, async () => {
      const { v, served } = await cut(mode)
      await goto(v, 91)
      await lost(v, words).waitFor({ timeout: 20_000 })
      served.mode = 'ok'
      await lost(v, words).locator('button').click()
      await text(v, 91).waitFor()
      expect(v.errors).toEqual([])
    })

  test('two servers that tag the same file differently: it opens and reads as one', async () => {
    const served: Served = { ...file(), etag: (start) => (start < 0 ? '"a"' : '"b"') }
    const v = await open(served)
    await text(v, 1).waitFor()
    await goto(v, 91)
    await text(v, 91).waitFor()
    expect(await v.page.locator('.de-pdf-lost').count()).toBe(0)
  })

  test('a page whose data is here says nothing when it is drawn again; the lost pages are said once', async () => {
    const { v } = await cut(404)
    await goto(v, 91)
    await lost(v, 'no longer on the server').waitFor({ timeout: 20_000 })
    expect(await v.page.locator('.de-pdf-lost [role]').count()).toBe(0)
    expect(await v.page.locator('.de-pdf-said').innerText()).toContain('no longer on the server')
    // whatever page 1 says from the moment it comes back into the DOM
    await v.page.evaluate(() => {
      const w = window as unknown as { flashed: boolean }
      w.flashed = false
      new MutationObserver(() => (w.flashed ||= !!document.querySelector('.de-pdf-page[data-page="1"] .de-pdf-lost'))).observe(document.body, { childList: true, subtree: true })
    })
    await goto(v, 1)
    await text(v, 1).waitFor()
    await v.page.waitForTimeout(1500)
    expect(await v.page.evaluate(() => (window as unknown as { flashed: boolean }).flashed)).toBe(false)
    expect(await v.page.locator('.de-pdf-said').innerText()).toBe('')
  })

  test('a 200 with the same file is used; another file in its place (length, ETag and date) is not mixed in', async () => {
    const { v } = await cut('whole')
    await goto(v, 91)
    await text(v, 91).waitFor()
    for (const change of [(s: Served) => ((s.etag = '"two"'), (s.modified = 'Tue, 02 Jan 2024 00:00:00 GMT')), (s: Served) => (s.bytes = BYTES.subarray(0, BYTES.length - 7))]) {
      const { v: w, served } = await cut('drop')
      await goto(w, 91)
      await lost(w, 'the connection failed').waitFor({ timeout: 20_000 })
      change(served)
      served.mode = 'ok'
      await lost(w, 'the connection failed').locator('button').click()
      await lost(w, 'has changed on the server').waitFor()
    }
  })

  test('Plain text, Print and Download say that a part is missing and give nothing', async () => {
    const { v, served } = await cut('drop')
    let downloads = 0
    v.page.on('download', () => downloads++)
    for (const label of ['Plain text', 'Print', 'PDF document']) {
      await v.menu(label)
      await v.page.locator('.de-toast', { hasText: 'the connection failed' }).waitFor({ timeout: 25_000 })
      await v.page.locator('.de-toast').waitFor({ state: 'detached', timeout: 10_000 })
    }
    expect(downloads).toBe(0)
    expect(await v.page.locator('iframe[src^="blob:"]').count()).toBe(0)
    // and all of it once the server is back
    served.mode = 'ok'
    const out = await v.downloadAs('Plain text')
    expect(out.text).toContain('Last line of page 150')
    expect((await v.downloadAs('PDF document')).bytes.length).toBe(BYTES.length)
  })

  test('closed while a part is asked for again: no more requests', async () => {
    const { v, served } = await cut('drop')
    await goto(v, 91)
    await v.page.waitForTimeout(300)
    await v.chooseFile(() => v.menu('Open…'), { name: 'other.txt', mimeType: 'text/plain', buffer: Buffer.from('other') })
    await v.page.locator('.de-pdf').waitFor({ state: 'detached' })
    const asked = served.asked
    await v.page.waitForTimeout(5000)
    expect(served.asked).toBe(asked)
    expect(v.errors).toEqual([])
  })
})

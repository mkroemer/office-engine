/** The tabs: their colors, chart sheets, the selected one in view (#196) */
import { expect, test } from 'bun:test'
import { rows } from '../test/xlsx-builder'
import { chartBook } from '../test/xlsx-chartsheet'
import { useBrowser, viewer } from './harness'

useBrowser()

const open = async (blob: Blob, editable = true, width = 1100) => {
  const body = Buffer.from(await blob.arrayBuffer())
  const v = await viewer({ src: 'gen/tabs.xlsx', name: 'tabs.xlsx', editable }, { viewport: { width, height: 600 }, setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body })) })
  await v.page.getByRole('tab').first().waitFor()
  return v
}
type V = Awaited<ReturnType<typeof open>>
const tabs = (v: V) => v.page.getByRole('tab').allTextContents()
const look = (v: V, name: string) =>
  v.page.getByRole('tab', { name, exact: true }).evaluate((el) => {
    const s = getComputedStyle(el)
    return { back: s.backgroundColor, ink: s.color, line: s.boxShadow }
  })

test('colored tabs, their names readable; a chart sheet shows its chart and nothing to edit; back to the cells', async () => {
  const v = await open(await chartBook())
  expect(await tabs(v)).toEqual(['Data', 'Graph', 'Notes'])
  // selected: the usual tab with a line of the color; the others filled with theirs, in the ink that reads
  expect((await look(v, 'Data')).line).toContain('rgb(112, 48, 160)')
  expect(await look(v, 'Graph')).toMatchObject({ back: 'rgb(255, 192, 0)', ink: 'rgb(0, 0, 0)' })
  await v.page.getByRole('tab', { name: 'Graph' }).click()
  const chart = v.page.locator('.de-xl-chartsheet img.de-xl-chart')
  await chart.waitFor()
  expect((await chart.boundingBox())!.width).toBeGreaterThan(900)
  expect(await v.page.locator('.de-grid').count()).toBe(0)
  expect(await v.page.getByRole('tab', { name: 'Graph' }).getAttribute('aria-selected')).toBe('true')
  expect(await look(v, 'Data')).toMatchObject({ back: 'rgb(112, 48, 160)', ink: 'rgb(255, 255, 255)' })
  await v.page.getByRole('tab', { name: 'Data' }).click()
  await v.page.locator('.de-grid').waitFor()
  expect(await chart.count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('a file saved on a chart sheet opens on it, to be read too', async () => {
  const v = await open(await chartBook('activeTab="1"'), false)
  await v.page.locator('.de-xl-chartsheet img.de-xl-chart').waitFor()
  expect(v.errors).toEqual([])
})

test('the selected tab is brought into view', async () => {
  const more = Array.from({ length: 30 }, (_, i) => ({ name: `Another sheet ${i + 1}`, rows: rows([[i]]) }))
  const v = await open(await chartBook('activeTab="32"', more), false, 700)
  const inView = (name: string) =>
    v.page.getByRole('tab', { name, exact: true }).evaluate((el) => {
      const strip = el.parentElement!.getBoundingClientRect()
      const at = el.getBoundingClientRect()
      return at.left >= strip.left - 1 && at.right <= strip.right + 1
    })
  await v.page.waitForFunction(() => document.querySelector('.de-tabs')!.scrollLeft > 0)
  expect(await inView('Another sheet 30')).toBe(true)
  expect(v.errors).toEqual([])
})

test('a formula being typed stays open over the tab of a chart sheet, as over any other', async () => {
  const v = await open(await chartBook())
  await v.page.locator('.de-grid').click({ position: { x: 300, y: 100 } })
  await v.page.keyboard.type('=SUM(')
  const typed = v.page.locator('.de-fx-input')
  await v.page.getByRole('tab', { name: 'Graph' }).click()
  await v.page.locator('.de-xl-chartsheet').waitFor()
  await v.page.getByRole('tab', { name: 'Data' }).click()
  await v.page.locator('.de-grid').waitFor()
  expect(await typed.inputValue()).toBe('=SUM(')
  expect(v.errors).toEqual([])
})

test('a file read by ranges gets its tab colors once it is open', async () => {
  const body = Buffer.from(await (await chartBook()).arrayBuffer())
  let parts = 0
  const v = await viewer({ src: 'gen/tabs.xlsx', name: 'tabs.xlsx' }, {
    setup: (v) =>
      v.page.route('**/gen/**', (r) => {
        const range = /bytes=(\d+)-(\d*)/.exec(r.request().headers()['range'] ?? '')
        if (!range) return r.fulfill({ body })
        parts++
        const from = Number(range[1])
        const to = Math.min(range[2] ? Number(range[2]) : body.length - 1, body.length - 1)
        return r.fulfill({ status: 206, headers: { 'content-range': `bytes ${from}-${to}/${body.length}` }, body: body.subarray(from, to + 1) })
      }),
  })
  await v.page.waitForFunction(() => document.querySelectorAll('.de-tab-colored').length === 3)
  expect(await look(v, 'Graph')).toMatchObject({ back: 'rgb(255, 192, 0)' })
  expect((await look(v, 'Data')).line).toContain('rgb(112, 48, 160)')
  expect(parts).toBeGreaterThan(1)
  expect(v.errors).toEqual([])
})

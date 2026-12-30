/** What a view costs follows the rows that show, not how far apart they are (#1156) */
import { expect, test } from 'bun:test'
import { book } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const MODK = process.platform === 'darwin' ? 'Meta' : 'Control'
const cell = (ref: string, text: string) => `<c r="${ref}" t="inlineStr"><is><t>${text}</t></is></c>`
const row = (r: number, attrs = '', text = `row ${r}`) => `<row r="${r}"${attrs}>${cell(`A${r}`, text)}</row>`
const ten = Array.from({ length: 10 }, (_, i) => row(i + 1)).join('')

/** opens the sheet, selects, moves with the keys, goes to the row `far` and back: each soon, whatever lies between */
async function walks(sheet: { head?: string; rows: string }, far: number) {
  const blob = await book({ sheets: [{ name: 'S', ...sheet }] })
  const body = Buffer.from(await blob.arrayBuffer())
  let from = Date.now()
  const v = await viewer({ src: 'gen/gap.xlsx', name: 'gap.xlsx', editable: true }, { setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body })) })
  await v.waitShown('A10', 'row 10')
  const soon = async (what: string, limit: number) => {
    const took = Date.now() - from
    console.log(`${far} ${what}: ${took} ms`)
    expect({ what, late: took > limit }).toEqual({ what, late: false })
    from = Date.now()
  }
  await soon('open', 15_000)
  const at = (ref: string) => v.page.waitForFunction((r) => (document.querySelector('.de-fx-ref input') as HTMLInputElement | null)?.value === r, ref, { timeout: 8_000 })
  await v.clickCell('A9')
  await v.page.keyboard.press('ArrowDown')
  await at('A10')
  await soon('click and key', 5_000)
  await v.page.keyboard.press('ArrowDown')
  await at(`A${far}`)
  await v.waitShown(`A${far}`, `row ${far}`)
  await soon('down to the far row', 8_000)
  await v.page.keyboard.press('ArrowUp')
  await at('A10')
  // (a page on from the tenth row is past the gap: the far row, or one of the empty ones after it)
  await v.page.keyboard.press('PageDown')
  await v.page.waitForFunction((r) => Number((document.querySelector('.de-fx-ref input') as HTMLInputElement | null)?.value.slice(1)) >= r, far, { timeout: 8_000 })
  await v.page.keyboard.press(`${MODK}+Home`)
  await at('A1')
  await v.waitShown('A1', 'row 1')
  await soon('back', 8_000)
  // (it goes quiet: nothing is read, drawn and read again)
  const busy = await v.page.evaluate(
    () =>
      new Promise<number>((done) => {
        let long = 0
        new PerformanceObserver((list) => list.getEntries().forEach((e) => (long += e.duration))).observe({ entryTypes: ['longtask'] })
        setTimeout(() => done(long), 2_000)
      }),
  )
  expect(busy).toBeLessThan(500)
  expect(v.errors).toEqual([])
}

test('a row a million below the one before it, the rows between not listed (zeroHeight)', async () => {
  const far = 1_048_576
  await walks({ head: '<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>', rows: ten + row(far) }, far)
}, 120_000)

test('a hundred thousand rows listed as hidden one by one', async () => {
  const hidden = Array.from({ length: 99_990 }, (_, i) => `<row r="${i + 11}" hidden="1"/>`).join('')
  await walks({ rows: ten + hidden + row(100_001) }, 100_001)
}, 120_000)

test('a merged cell shows its text where its first row is hidden in the middle of the gap', async () => {
  const hidden = Array.from({ length: 9_990 }, (_, i) => (i + 11 === 5_000 ? row(5_000, ' hidden="1"', 'joined') : `<row r="${i + 11}" hidden="1"/>`)).join('')
  const blob = await book({ sheets: [{ name: 'S', rows: ten + hidden + row(10_001, '', ''), tail: '<mergeCells count="1"><mergeCell ref="A5000:A10001"/></mergeCells>' }] })
  const body = Buffer.from(await blob.arrayBuffer())
  const v = await viewer({ src: 'gen/gap.xlsx', name: 'gap.xlsx' }, { setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body })) })
  await v.waitShown('A10', 'row 10')
  await v.page.getByText('joined', { exact: true }).waitFor({ timeout: 8_000 })
  expect(v.errors).toEqual([])
}, 60_000)

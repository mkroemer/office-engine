/** #411: what the viewer saves says when it was changed and by whom, and *Document details* shows it */
import { describe, expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { useBrowser, viewer } from './harness'

useBrowser()

const coreOf = async (bytes: Buffer) => {
  const zip = await ZipArchive.open(new BlobSource(new Blob([new Uint8Array(bytes)])))
  return zip.has('docProps/core.xml') ? zip.text('docProps/core.xml') : ''
}
const modified = (core: string) => /<dcterms:modified[^>]*>([^<]*)</.exec(core)?.[1]

describe('#411 a saved file says when it was changed', () => {
  test('saved as opened: as it was; typed in and saved: now, by the user of the host', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true, me: 'Ann' })
    await v.page.locator('.de-ebar').waitFor()
    const before = await coreOf((await v.save()).bytes)
    await v.page.locator('.de-page [data-pa] [data-o]').first().click()
    await v.page.keyboard.type('Hallo')
    const from = Math.floor(Date.now() / 1000) * 1000
    const core = await coreOf((await v.save()).bytes)
    expect(core).toContain('<cp:lastModifiedBy>Ann</cp:lastModifiedBy>')
    expect(Date.parse(modified(core)!)).toBeGreaterThanOrEqual(from)
    expect(modified(core)).not.toBe(modified(before))
    // (saved again with no edit between, a second later: the same time)
    await v.page.waitForTimeout(1100)
    expect(await coreOf((await v.save()).bytes)).toBe(core)
    await v.menu('Document details')
    const shown = await v.page.locator('.de-details').innerText()
    expect(shown).toContain('Ann')
    expect(shown).toContain(String(new Date().getFullYear()))
    expect(v.errors).toEqual([])
  })

  test('a diagram edited in the code pane and saved as .docx says when', async () => {
    const v = await viewer({ src: 'samples/flowchart.mmd', editable: true, onSave: true, me: 'Ann' })
    await v.page.getByTestId('de-code-toggle').click()
    const input = v.page.getByTestId('de-source-input')
    await input.waitFor()
    await input.focus()
    await v.page.keyboard.press('ControlOrMeta+End')
    await v.page.keyboard.type('\n  Zed --> Yak')
    const core = await coreOf((await v.save()).bytes)
    expect(modified(core)).toBeDefined()
    expect(core).toContain('<cp:lastModifiedBy>Ann</cp:lastModifiedBy>')
    expect(v.errors).toEqual([])
  })
})

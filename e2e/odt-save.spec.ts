import { describe, expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

const ODT = 'application/vnd.oasis.opendocument.text'
const zipOf = (bytes: Uint8Array) => ZipArchive.open(new BlobSource(new Blob([new Uint8Array(bytes)])))

describe('an OpenDocument text file saved as .odt (nativeOdf)', () => {
  test('opened, edited, saved: the file with the edit in it, opened again', async () => {
    const original = await zipOf(await Bun.file(`${SAMPLES}/sample.odt`).bytes())
    const before = await original.text('content.xml')
    const v = await viewer({ src: 'samples/sample.odt', nativeOdf: true, onSave: true })
    const { page } = v
    expect(await v.title()).toBe('sample.odt')
    expect(await page.locator('.de-badge').innerText()).toBe('ODT')
    await v.edit()
    // what such a file could not hold is not offered
    for (const name of ['Page setup', 'Header & footer', 'Track changes']) expect([name, await v.btn(name).isDisabled()]).toEqual([name, true])
    await v.selectText('Quarterly Report', 'end')
    await page.keyboard.type(' (edited)')
    expect(await v.pagesText()).toContain('Quarterly Report (edited)')
    const out = await v.save()
    expect(out.name).toBe('sample.odt')
    const zip = await zipOf(out.bytes)
    expect(zip.list()[0]).toMatchObject({ name: 'mimetype', method: 0 })
    expect(await zip.text('mimetype')).toBe(ODT)
    expect(await zip.text('content.xml')).toBe(before.replace('Quarterly Report<', 'Quarterly Report (edited)<'))
    expect(await zip.text('styles.xml')).toBe(await original.text('styles.xml'))
    expect(zip.list().map((e) => e.name)).toEqual(original.list().map((e) => e.name))

    // undone: the file as it was
    for (let i = 0; i < 12 && (await v.pagesText()).includes('(e'); i++) await page.keyboard.press('ControlOrMeta+z')
    expect(await (await zipOf((await v.save()).bytes)).text('content.xml')).toBe(before)
    expect(v.errors).toEqual([])
  })

  test('File menu, details and downloads say what is saved', async () => {
    const v = await viewer({ src: 'samples/sample.odt', nativeOdf: true })
    const { page } = v
    const labels = await v.menuLabels()
    expect(labels).toEqual(expect.arrayContaining(['OpenDocument text', 'Word document', 'PDF document']))
    const odt = await v.downloadAs('OpenDocument text')
    expect(odt.name).toBe('sample.odt')
    expect(await (await zipOf(odt.bytes)).text('mimetype')).toBe(ODT)
    const docx = await v.downloadAs('Word document')
    expect(docx.name).toBe('sample.docx')
    expect((await zipOf(docx.bytes)).has('word/document.xml')).toBe(true)
    await v.menu('Document details')
    const details = await page.locator('.de-dialog').innerText()
    expect(details).toContain('OpenDocument text')
    expect(details).not.toContain('opened as')
    expect(v.errors).toEqual([])
  })
})

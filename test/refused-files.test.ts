import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { zipSync, strToU8 } from 'fflate'
import { Engine } from '../src/core/worker/engine'
import type { OpenParams } from '../src/core/worker/protocol'
import { encryptAgile, encryptStandard } from './encrypt'

const opened = async (bytes: Uint8Array | string, params: OpenParams = {}, type = '') => {
  const engine = new Engine(() => {})
  return engine.open(new Blob([bytes as BlobPart], { type }), params)
}
const says = (bytes: Uint8Array | string, name: string, type?: string) => opened(bytes, { name }, type).then(() => 'opened', (e: Error & { code?: string }) => e.code ?? e.message)

const PAGE = '<!DOCTYPE html>\n<html><head><title>404 Not Found</title></head><body><h1>404 Not Found</h1></body></html>'
const INSTEAD = 'the address may be wrong, or the server sent an error page instead of the file'

describe('#395 a file that is not what its name says', () => {
  test('a web page under the name of a PDF file or a picture is a download that failed', async () => {
    expect(await says(PAGE, 'invoice.pdf')).toBe(`This is a web page or an XML text, not a PDF file: ${INSTEAD}`)
    expect(await says(PAGE, 'invoice.PDF', 'text/html')).toBe(`This is a web page or an XML text, not a PDF file: ${INSTEAD}`)
    expect(await says(PAGE, 'logo.png')).toBe(`This is a web page or an XML text, not a PNG image: ${INSTEAD}`)
    expect(await says(`\uFEFF${PAGE}`, 'photo.jpg')).toContain('not a JPEG image')
    expect(await says('<?xml version="1.0"?><Error><Code>AccessDenied</Code></Error>', 'a.pdf')).toContain('not a PDF file')
    expect(await says(PAGE, 'book.xlsb')).toContain('not an Excel workbook')
    expect(await says(PAGE, 'report.docx')).toBe(`This is a web page or an XML text, not a Word, Excel or PowerPoint document: ${INSTEAD}`)
  })
  test('what is no failed download opens as before', async () => {
    expect(await says(PAGE, 'page.html')).toBe('opened')
    expect(await says(PAGE, 'page')).toBe('opened')
    expect(await says(PAGE, 'export.php', 'text/html')).toBe('opened')
    expect(await says(PAGE, 'old.doc')).toBe('opened')
    expect(await says('not found', 'a.pdf')).toBe('opened')
    expect(await says('<svg xmlns="http://www.w3.org/2000/svg"/>', 'logo.png')).toBe('opened')
    expect((await opened(PAGE, { name: 'a.pdf', language: 'html' })).name).toBe('a.pdf')
  })
  test('an Excel binary workbook says so, by its type or by the name of its main part', async () => {
    const rels = '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.bin"/></Relationships>'
    const types = (t: string) => `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="bin" ContentType="${t}"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`
    for (const t of ['application/vnd.ms-excel.sheet.binary.macroEnabled.main', 'application/octet-stream']) {
      const file = zipSync({ '[Content_Types].xml': strToU8(types(t)), '_rels/.rels': strToU8(rels), 'xl/workbook.bin': new Uint8Array([131, 1, 0]) })
      for (const name of ['book.xlsb', 'book.xlsx', 'book']) expect(await says(file, name)).toBe('This is an Excel binary workbook (.xlsb), which cannot be opened here: open it in Excel and save it as .xlsx')
    }
  })
})

describe('#395 a workbook Excel encrypted with its own password', () => {
  const book = new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.xlsx`))
  const OWN = 'VelvetSweatshop'
  const agile = (password: string, spinCount = 1000) => encryptAgile(book, password, { spinCount })
  test('opens without a password, and is not called protected', async () => {
    for (const file of [agile(OWN), agile(OWN, 100_000), encryptStandard(book, OWN)]) {
      const r = await opened(file, { name: 'book.xlsx' })
      expect(r.kind).toBe('xlsx')
      expect(r.encrypted).toBeUndefined()
    }
  })
  test('one with a password of its user asks as before, and opens with it alone', async () => {
    for (const file of [agile('secret'), encryptStandard(book, 'secret')]) {
      expect(await says(file, 'book.xlsx')).toBe('password-required')
      expect(await opened(file, { name: 'book.xlsx', password: 'wrong' }).catch((e) => e.code)).toBe('wrong-password')
      expect((await opened(file, { name: 'book.xlsx', password: 'secret' })).encrypted).toBe(true)
    }
  })
  test('a password given that is not needed does no harm', async () => {
    const r = await opened(agile(OWN), { name: 'book.xlsx', password: 'of another file' })
    expect([r.kind, r.encrypted]).toEqual(['xlsx', undefined])
  })
  test('a file slower to try than Office makes them is asked for at once', async () => {
    const file = agile('secret', 100_001)
    const from = performance.now()
    expect(await says(file, 'book.xlsx')).toBe('password-required')
    expect(performance.now() - from).toBeLessThan(2000)
  })
})

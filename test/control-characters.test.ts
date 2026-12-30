/** Text files with a control character in them, and those that begin with "PK", are text (#741). */
import { describe, expect, test } from 'bun:test'
import { parasToDocx } from '../src/core/convert'
import type { Block, Paragraph } from '../src/core/docx/types'
import { endOfText, heldText } from '../src/core/markdown/control'
import { saveMarkdown } from '../src/core/markdown/save'
import { htmlParas, markdownParas, plainFormat } from '../src/core/plain'
import { mergeSource } from '../src/core/plainmerge'
import { Engine } from '../src/core/worker/engine'
import { docxBodyHtml } from '../src/react/file/text'

const enc = (s: string) => new TextEncoder().encode(s)
const read = (name: string | undefined, text: string | Uint8Array, type?: string) => {
  const b = typeof text === 'string' ? enc(text) : text
  return plainFormat(name, type, b.subarray(0, 4096), b.length <= 4096)
}

async function rows(name: string, text: string | Uint8Array): Promise<string[][]> {
  const engine = new Engine(() => {})
  await engine.open(new Blob([(typeof text === 'string' ? enc(text) : text) as Uint8Array<ArrayBuffer>]), { name })
  return cells(engine)
}
async function cells(engine: Engine): Promise<string[][]> {
  await engine.call('xlsx.load', [0])
  for (let i = 0; i < 100 && !((await engine.call('xlsx.block', [0, 0, 1])) as any).rows.length; i++) await new Promise((r) => setTimeout(r, 5))
  return ((await engine.call('xlsx.block', [0, 0, 5000])) as any).rows.map((r: any) => r.cells.map((c: any) => c[1]))
}

describe('a CSV file', () => {
  test('with the separator of a barcode in it: the character is in the cell, the saved workbook and the exported CSV', async () => {
    const engine = new Engine(() => {})
    await engine.open(new Blob([enc('code,qty\n0108\x1d21A,5\n')]), { name: 'scan.csv' })
    expect(await cells(engine)).toEqual([['code', 'qty'], ['0108\x1d21A', '5']])
    expect(await ((await engine.call('xlsx.text', [0, ','])) as Blob).text()).toContain('0108\x1d21A,5')
    const again = new Engine(() => {})
    await again.open((await engine.call('save', [])) as Blob, { name: 'scan.xlsx' })
    expect(await cells(again)).toEqual([['code', 'qty'], ['0108\x1d21A', '5']])
  })

  test('that ends with Ctrl+Z, one or a block of them: no row of its own', async () => {
    const want = [['code', 'qty'], ['A1', '5']]
    for (const end of ['\x1a', '\n\x1a', '\r\n\x1a', '\n' + '\x1a'.repeat(117), '\n' + '\x1a'.repeat(9000)]) expect(await rows('dos.csv', `code,qty\nA1,5${end}`)).toEqual(want)
    // (nothing but it)
    expect(await rows('dos.csv', '\x1a\x1a\x1a')).toEqual([])
    // (one in the text stays)
    expect(await rows('dos.csv', 'code,qty\n\x1aA1,5\n')).toEqual([['code', 'qty'], ['\x1aA1', '5']])
  })

  test('that begins with PK, also as .xls and without an extension', async () => {
    const want = [['PK_ID', 'Name'], ['1', 'Item']]
    expect(await rows('pk.csv', 'PK_ID,Name\n1,Item\n')).toEqual(want)
    expect(await rows('pk.xls', 'PK_ID\tName\n1\tItem\n')).toEqual(want)
    expect(await rows('export', 'PK_ID,Name\n1,Item\n')).toEqual(want)
    expect(await rows('two.csv', 'PK')).toEqual([['PK']])
  })
})

describe('what a file is', () => {
  test('control characters are allowed where the name or the type says text', () => {
    for (const [name, format] of [['a.csv', 'csv'], ['a.md', 'markdown'], ['a.txt', 'text'], ['a.log', 'text'], ['a.html', 'html'], ['a.py', 'code'], ['a.rb', 'code']] as const) expect([name, read(name, 'one\x1dtwo\nthree\x7f\x01\x1f four\n')]).toEqual([name, format])
    expect(read('export', 'a\x1db,1\n', 'text/csv')).toBe('csv')
    expect(read(undefined, 'a\x1db,1\n')).toBeNull()
    expect(read('data.bin', 'a\x1db,1\n', 'application/octet-stream')).toBeNull()
  })

  test('every field with a separator in it: still text', () => {
    expect(read('scan.csv', '0108\x1d21A,5\n'.repeat(200))).toBe('csv')
    expect(read('scan.csv', enc('0108\x1d21A,é\n'.repeat(200)))).toBe('csv')
  })

  test('a NUL, many control characters, and the bytes of a program, a picture or an encrypted file are none', () => {
    const not = /“a\.csv” is .*not a text file/
    expect(() => read('a.csv', 'a\0b,1\n')).toThrow(not)
    expect(() => read('a.csv', '\x01\x02\x03\x04ab')).toThrow(not)
    expect(() => read('a.csv', enc('MZ\x90\x01\x03\x01\x02'))).toThrow(not)
    expect(() => read('a.csv', new Uint8Array([0x89, 0x50, 0x4e, 0x47, 13, 10, 26, 10, 0, 0]))).toThrow('“a.csv” is a PNG image, not a text file')
    // (UTF-16 without a byte order mark)
    expect(() => read('a.csv', new Uint8Array([97, 0, 44, 0, 98, 0]))).toThrow(not)
    // random bytes without a NUL
    let x = 7
    const noise = Uint8Array.from({ length: 600 }, () => ((x = (x * 1103515245 + 12345) & 0x7fffffff), 1 + ((x >> 12) % 255)))
    expect(() => read('a.csv', noise)).toThrow(not)
  })

  test('a ZIP file is one by its first four bytes, whatever its name', async () => {
    for (const end of [[3, 4], [5, 6], [7, 8]]) expect(read('a.csv', new Uint8Array([0x50, 0x4b, ...end, 1, 2, 3]))).toBeNull()
    for (const name of ['a.docx', 'a.csv']) {
      await expect(new Engine(() => {}).open(new Blob([new Uint8Array([0x50, 0x4b, 3, 4, 20, 0, 0, 0])]), { name })).rejects.toThrow(/ZIP archive that ends too soon/)
    }
    await expect(new Engine(() => {}).open(new Blob(['PKG notes']), { name: 'notes.docx' })).rejects.toThrow(/its content does not match its name/)
  })
})

/** the blocks of the document a file opens as */
async function opened(file: Blob, name: string): Promise<Block[]> {
  const out: Block[] = []
  const engine = new Engine((event, data) => event === 'docx:blocks' && out.push(...(data as Block[])))
  await engine.open(file, { name })
  await engine.call('docx.start', [])
  return out
}
const blocksOf = async (paras: Parameters<typeof parasToDocx>[0]) => opened(await parasToDocx(paras), 'a.docx')
const text = (b: Block) => ((b as Paragraph).runs ?? []).map((r) => (r.t === 'text' ? r.text : '')).join('')
/** `!` typed at the end of the paragraph that says `word` */
const edited = (blocks: Block[], word: string) =>
  blocks.map((b) => (text(b) === word ? ({ ...b, runs: [...(b as Paragraph).runs, { ...(b as Paragraph).runs.at(-1)!, text: '!' }] } as Block) : b))

describe('a Markdown file', () => {
  const cases: [string, string, string][] = [
    ['a paragraph', 'one\x1dtwo\n\nend\n', 'one\x1dtwo\n\nend!\n'],
    ['Ctrl+Z at the end', 'one\x1dtwo\n\nend\n\x1a', 'one\x1dtwo\n\nend!\n\x1a'],
    ['a list, code and a table before it', '- a\x01\n- b\n\n```\nc\x1dd\n```\n\n| x |\n|--|\n| y\x1f |\n\nend\n', '- a\x01\n- b\n\n```\nc\x1dd\n```\n\n| x |\n|--|\n| y\x1f |\n\nend!\n'],
    ['a form feed between two pages, at the start of a line and on its own, and a vertical tab', 'one\ftwo\n\fthree\n\n\f\n# H\f\n\n- a\x0bb\n\nend\n', 'one\ftwo\n\fthree\n\n\f\n# H\f\n\n- a\x0bb\n\nend!\n'],
    ['an escape sequence', '\x1b[1mbold\n\nend\n', '\x1b[1mbold\n\nend!\n'],
  ]
  for (const [name, md, want] of cases) {
    test(`${name}: the characters are in the file after an edit beside them`, async () => {
      expect(saveMarkdown(md, edited(await blocksOf(markdownParas(md)), 'end'))).toEqual({ text: want, lost: [] })
    })
  }

  test('they are shown as their pictures, and an edited paragraph keeps them', async () => {
    const blocks = await blocksOf(markdownParas('0108\x1d21A\n\x1a'))
    expect(blocks.map(text)).toEqual(['0108␝21A'])
    expect(saveMarkdown('0108\x1d21A\n\x1a', edited(blocks, '0108␝21A')).text).toBe('0108\x1d21A!\n\x1a')
  })

  test('a file with the picture itself keeps it', async () => {
    const md = 'GS is ␝, not \x1f\n\nend\n'
    expect(saveMarkdown(md, edited(await blocksOf(markdownParas(md)), 'end')).text).toBe('GS is ␝, not \x1f\n\nend!\n')
  })
})

test('a web page: what was not edited keeps them', async () => {
  const html = '<p>one\x01two</p>\n<p>end</p>\n'
  const blocks = await blocksOf(htmlParas(html))
  expect(mergeSource(html, edited(blocks, 'end'), (t) => docxBodyHtml([t], new Map(), 'file')).text).toContain('<p>one\x01two</p>')
})

test('a web page: a link with one in its address, a place, a mail address or a file, is not edited by an edit elsewhere', async () => {
  for (const href of ['http://x.y/a\x1db', '#a\x1cb', 'mailto:a\x01@x.y', 'docs/\x1f1.html']) {
    const html = `<p><a href="${href}">link</a> text</p>\n<p>alpha</p>\n<p class="k">end</p>\n`
    const blocks = await blocksOf(htmlParas(html))
    const out = mergeSource(html, edited(blocks, 'alpha'), (t) => docxBodyHtml([t], new Map(), 'file')).text
    expect(out).toContain(`<p><a href="${href}">link</a> text</p>\n`)
    expect(out).toContain('<p class="k">end</p>')
    expect(out).not.toContain('<p>alpha</p>')
  }
})

test('many Ctrl+Z that do not end the file take no time, in a text, a Markdown and a CSV file', async () => {
  const text = 'x\n'.repeat(3000) + '\x1a'.repeat(200_000) + 'y\n'
  const t = performance.now()
  expect(heldText(text).text).toHaveLength(text.length)
  expect(endOfText(text)).toBe(text.length)
  expect(endOfText('a\x1ab\x1a\x1a')).toBe(3)
  expect(endOfText('\x1a')).toBe(0)
  expect(performance.now() - t).toBeLessThan(500)
  await new Engine(() => {}).open(new Blob([enc(text)]), { name: 'a.txt' })
  expect(performance.now() - t).toBeLessThan(4000)
})

test('a text file: Ctrl+Z at its end is no paragraph', async () => {
  const blocks = await opened(new Blob(['one\ntwo\n\x1a']), 'a.txt')
  expect(blocks.map((b) => (b as Paragraph).runs.length)).toEqual([1, 1, 0])
})

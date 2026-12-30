import { describe, expect, test } from 'bun:test'
import { parasToDocx } from '../src/core/convert'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { rebuildZip } from '../src/core/zipwrite'
import { docxParas, useBrowser, viewer } from './harness'

useBrowser()

describe('large plain imports in Chromium', () => {
  for (const kind of ['markdown', 'html', 'code'] as const) {
    test(`${kind}: imports beyond V8's function-argument limit`, async () => {
      const v = await viewer({}, { page: 'plain.html' })
      const result = await v.page.evaluate((kind) => {
        const { htmlParas, markdownParas } = (window as unknown as { __plain: typeof import('../src/core/plain') }).__plain
        const count = 150_000
        const ps = kind === 'html'
          ? htmlParas('<h1>First</h1>' + '<p>paragraph</p>'.repeat(count) + '<h1>Last</h1>')
          : markdownParas(kind === 'code' ? '```text\n' + 'line\n'.repeat(count) + '```\n\nLast\n' : '# First\n\n' + 'paragraph\n\n'.repeat(count) + '# Last\n')
        const text = (i: number) => ps[i].runs.map((r) => r.text).join('')
        return { count: ps.length, first: kind === 'code' ? text(0).split('line').length - 1 : text(0), last: text(ps.length - 1) }
      }, kind)
      expect(result).toEqual({ count: kind === 'code' ? 2 : 150_002, first: kind === 'code' ? 150_000 : 'First', last: 'Last' })
      expect(v.errors).toEqual([])
    })
  }
})

test('a document beyond the browser scroll-height limit reaches, finds and edits its last page', async () => {
  // Tall pages exercise the same scroll limit as a many-thousand-page Markdown
  // import, without making the regression test parse a 50 MB fixture.
  const blob = await parasToDocx(Array.from({ length: 200 }, (_, i) => ({ runs: [{ text: i === 199 ? 'END_MARKER' : `Page ${i + 1}` }] })))
  const zip = await ZipArchive.open(new BlobSource(blob))
  const xml = (await zip.text('word/document.xml'))
    .replace(/<w:pgSz[^>]*\/>/, '<w:pgSz w:w="12240" w:h="2000000"/>')
    .replaceAll('<w:p>', '<w:p><w:pPr><w:pageBreakBefore/></w:pPr>')
  const file = await rebuildZip(zip, new Map([['word/document.xml', xml]]), blob.type)
  const v = await viewer({ editable: true, onSave: true })
  await v.page.evaluate((bytes) => window.__setProps({ src: new Uint8Array(bytes), name: 'long.docx' }), [...new Uint8Array(await file.arrayBuffer())])
  await v.ready('docx')
  await v.page.waitForFunction(() => document.querySelector('.de-bar')?.textContent?.includes('of 200'))
  const height = await v.page.locator('.de-scroll').evaluate((el) => {
    el.scrollTop = el.scrollHeight
    return el.scrollHeight
  })
  expect(height).toBeLessThanOrEqual(12_000_000)
  await v.page.locator('.de-page[data-page="200"]').waitFor()
  expect(await v.page.locator('.de-page[data-page="200"]').textContent()).toContain('END_MARKER')

  await v.btn('Find & replace').click()
  const input = v.page.locator('.de-find input[aria-label="Find"]')
  await input.fill('END_MARKER')
  await input.press('Enter')
  await v.page.waitForFunction(() => {
    const p = document.querySelector('.de-page[data-page="200"] [data-pa]')?.getBoundingClientRect()
    const sc = document.querySelector('.de-scroll')?.getBoundingClientRect()
    return p && sc && p.top >= sc.top && p.bottom <= sc.bottom
  }, null, { timeout: 5000 }).catch(async (e) => {
    const state = await v.page.evaluate(() => {
      const s = document.querySelector('.de-scroll')!
      const p = document.querySelector('.de-page[data-page="200"] [data-pa]')
      return { top: s.scrollTop, height: s.scrollHeight, viewport: s.getBoundingClientRect().toJSON(), paragraph: p?.getBoundingClientRect().toJSON(), status: document.querySelector('.de-bar')?.textContent, matches: document.querySelector('.de-find-count')?.textContent, pages: [...document.querySelectorAll('.de-page')].map(p => ({ page: p.getAttribute('data-page'), top: (p as HTMLElement).style.top })) }
    })
    throw new Error(`${e}\n${JSON.stringify(state)}`)
  })
  // the keyboard stays in the Find field. What Find selects once the scroll has come to rest is the editor's selection
  // only; a caret put in the text before that is left alone (docx-jump.spec.ts)
  expect(await input.evaluate((el) => el === document.activeElement)).toBe(true)
  expect(await v.page.locator('.de-find-count').textContent()).toBe('1 / 1')
  await input.press('Escape')
  await v.selectText('END_MARKER', 'end')
  await v.page.keyboard.type('!')
  await v.page.waitForFunction(() => document.querySelector('.de-page[data-page="200"]')?.textContent?.includes('END_MARKER!'))
  const saved = await docxParas((await v.save()).bytes)
  expect(saved.at(-1)?.runs.filter((r) => r.t === 'text').map((r) => r.text).join('')).toBe('END_MARKER!')
  expect(v.errors).toEqual([])
})

/** a Markdown file opened in the editor, and what Save writes of it */
async function markdown(src: string) {
  const v = await viewer({ onSave: true, editable: true }, { wait: false })
  await v.page.evaluate((text) => window.__setProps({ src: new Blob([text]), name: 'notes.md' }), src)
  await v.ready('docx')
  await v.edit()
  const saved = async () => {
    const n = (await v.events('save')).length
    await v.menu('Save')
    return Buffer.from((await v.waitEvent('save', n + 1)).b64 as string, 'base64').toString('utf8')
  }
  return { v, saved }
}

test('text typed into an item of a numbered list: every other line is saved as the file has it', async () => {
  const { v, saved } = await markdown('Steps\n\n3) first\n4) second\n5) third\n')
  await v.selectText('second', 'end')
  await v.page.keyboard.type('!')
  await v.page.waitForFunction(() => document.querySelector('.de-pages')!.textContent!.includes('second!'))
  expect(await saved()).toBe('Steps\n\n3) first\n4) second!\n5) third\n')
  expect(v.errors).toEqual([])
})

test('two lines of a quote edited: both are saved, in the quote', async () => {
  const { v, saved } = await markdown('> alpha\n> beta\n')
  for (const word of ['alpha', 'beta']) {
    await v.selectText(word, 'end')
    await v.page.keyboard.type('!')
    await v.page.waitForFunction((word) => document.querySelector('.de-pages')!.textContent!.includes(`${word}!`), word)
  }
  expect(await saved()).toBe('> alpha!\n> beta!\n')
  expect(v.errors).toEqual([])
})

test('Enter in the middle of a quote line: no half and no later line is lost', async () => {
  const { v, saved } = await markdown('> alpha beta\n> gamma\n')
  await v.selectText('beta', 'start')
  await v.page.keyboard.press('Enter')
  // (the two lines are one paragraph, as CommonMark reads them: what follows the caret is the rest of it)
  await v.page.waitForFunction(() => [...document.querySelectorAll('.de-pages .de-p')].some((p) => p.textContent === 'beta gamma'))
  const text = await saved()
  for (const word of ['alpha', 'beta', 'gamma']) expect(text).toContain(word)
  expect(v.errors).toEqual([])
})

test('a row of badges: each is a box in the line with its alt text, nothing is fetched, and it is one thing to delete', async () => {
  const badge = (n: string) => `[![${n}](https://img.example/${n}.svg)](https://ci.example/${n})`
  const long = 'a very long description of a screenshot that goes on and on '.repeat(4).trim()
  const src = `# Project\n\n${badge('build')} ${badge('coverage')} ${badge('license')}\n\n![${long}](docs/shot.png)\n\nText.\n`
  const { v, saved } = await markdown(src)
  const asked: string[] = []
  v.page.on('request', (r) => /img\.example|shot\.png/.test(r.url()) && asked.push(r.url()))
  const boxes = v.page.locator('.de-page .de-away')
  await boxes.first().waitFor()
  expect(await boxes.allTextContents()).toEqual(['build', 'coverage', 'license', long])
  expect(await v.page.getByRole('img', { name: 'coverage' }).count()).toBe(1)
  const [a, b, c, d] = await boxes.evaluateAll((els) => els.map((e) => ({ ...e.getBoundingClientRect().toJSON(), cut: e.scrollWidth > e.clientWidth, para: e.closest('[data-pa]')!.getBoundingClientRect().toJSON() })))
  // in one line, as high as the line, not as wide as the page
  expect([b.top, c.top]).toEqual([a.top, a.top])
  expect(a.height).toBeLessThan(30)
  expect(c.right).toBeLessThan(a.para.right - 100)
  // the long one is cut at the width of the text
  expect([d.cut, d.right <= d.para.right + 1, d.height < 30]).toEqual([true, true, true])
  await boxes.nth(1).click()
  await v.page.keyboard.press('Backspace')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page .de-away').length === 3)
  expect(await saved()).toBe(src.replace(` ${badge('coverage')}`, ' '))
  expect(await v.page.locator('.de-img-sel').count()).toBe(0)
  expect(asked).toEqual([])
  expect(v.errors).toEqual([])
})

test('an .html file: Save changes it where it was typed, before and after its source is edited', async () => {
  const v = await viewer({ onSave: true, editable: true }, { wait: false })
  const src = '<html>\n<body>\n  <form action="/s"><label class="k">Name here</label> <input id="n"></form>\n  <p>two</p>\n</body>\n</html>\n'
  await v.page.evaluate((text) => window.__setProps({ src: new Blob([text]), name: 'page.html' }), src)
  await v.ready('docx')
  await v.edit()
  const saved = async () => {
    const n = (await v.events('save')).length
    await v.menu('Save')
    return Buffer.from((await v.waitEvent('save', n + 1)).b64 as string, 'base64').toString('utf8')
  }
  const type = async (after: string) => {
    await v.selectText(after, 'end')
    await v.page.keyboard.type('!')
    await v.page.waitForFunction((t) => document.querySelector('.de-pages')!.textContent!.includes(t), `${after}!`)
  }
  await type('here')
  const first = src.replace('here', 'here!')
  expect(await saved()).toBe(first)

  await v.page.getByTestId('de-code-toggle').click()
  const input = v.page.getByTestId('de-source-input')
  await input.waitFor()
  expect(await input.inputValue()).toBe(first)
  const edited = first.replace('<p>two</p>', '<p class="z">three</p>')
  await input.fill(edited)
  await v.page.waitForFunction(() => document.querySelector('.de-pages')!.textContent!.includes('three'))
  expect(await saved()).toBe(edited)
  // back to the document alone, which was built again from the edited source
  await v.page.getByTestId('de-code-toggle').click()
  await input.waitFor({ state: 'detached' })
  await v.edit()
  await type('three')
  expect(await saved()).toBe(edited.replace('three', 'three!'))
  expect(v.errors).toEqual([])
})

test('a .doc that is a web page in one file (MHTML): its picture is on the page, and in what Save writes, before and after an edit', async () => {
  const v = await viewer({ onSave: true, editable: true }, { wait: false })
  const png = 'iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAIAAAB7QOjdAAAADUlEQVR4nGP4zwAE/wEHAAH/4iOeWQAAAABJRU5ErkJggg=='
  const page = (src: string, words: string) => `<html><body><p>Weekly report</p><p>${words} <img src="${src}" width=300 height=150></p></body></html>`
  const file = [
    'MIME-Version: 1.0', 'Content-Type: multipart/related; boundary="b1"', '',
    '--b1', 'Content-Location: file:///C:/a.htm', 'Content-Type: text/html; charset="utf-8"', '', page('a_files/image001.png', 'Chart:'), '',
    '--b1', 'Content-Location: file:///C:/a_files/image001.png', 'Content-Transfer-Encoding: base64', 'Content-Type: image/png', '', png, '--b1--', '',
  ].join('\r\n')
  await v.page.evaluate((text) => window.__setProps({ src: new Blob([text]), name: 'page.doc' }), file)
  await v.ready('docx')
  await v.edit()
  const picture = v.page.locator('.de-page img')
  await v.page.waitForFunction(() => document.querySelector<HTMLImageElement>('.de-page img')?.naturalWidth === 2)
  expect(await picture.count()).toBe(1)
  const saved = async () => {
    const n = (await v.events('save')).length
    await v.menu('Save')
    const e = await v.waitEvent('save', n + 1)
    return [e.name, Buffer.from(e.b64 as string, 'base64').toString('utf8')]
  }
  const data = `data:image/png;base64,${png}`
  expect(await saved()).toEqual(['page.html', page(data, 'Chart:') + '\r\n'])
  await v.selectText('Chart:', 'end')
  await v.page.keyboard.type('!')
  await v.page.waitForFunction(() => document.querySelector('.de-pages')!.textContent!.includes('Chart:!'))
  expect(await saved()).toEqual(['page.html', page(data, 'Chart:!') + '\r\n'])
  expect(v.errors).toEqual([])
})

test('an .html file with a table: it is a table in the page, and what is typed in a cell is saved in that cell', async () => {
  const v = await viewer({ onSave: true, editable: true }, { wait: false })
  const src = '<p>Stock</p>\n<table class="t" border="1">\n  <tr><th>item</th><th>count</th></tr>\n  <tr><td>bolts</td><td class="n">12</td></tr>\n</table>\n'
  await v.page.evaluate((text) => window.__setProps({ src: new Blob([text]), name: 'page.html' }), src)
  await v.ready('docx')
  await v.edit()
  expect(await v.page.locator('.de-pages table').count()).toBe(1)
  await v.selectText('bolts', 'end')
  await v.page.keyboard.type(' M4')
  await v.page.waitForFunction(() => document.querySelector('.de-pages')!.textContent!.includes('bolts M4'))
  const n = (await v.events('save')).length
  await v.menu('Save')
  expect(Buffer.from((await v.waitEvent('save', n + 1)).b64 as string, 'base64').toString('utf8')).toBe(src.replace('bolts', 'bolts M4'))
  expect(v.errors).toEqual([])
})

test('a Markdown or .html file has no comments, which it could not keep (#699)', async () => {
  for (const [name, src] of [['a.md', '# Notes\n\nFirst paragraph.\n'], ['a.html', '<h1>Notes</h1>\n<p>First paragraph.</p>\n']] as const) {
    const v = await viewer({ onSave: true, editable: true, controller: true }, { wait: false })
    await v.page.evaluate(([text, n]) => window.__setProps({ src: new Blob([text!]), name: n }), [src, name] as const)
    await v.ready('docx')
    await v.edit()
    await v.selectText('First')
    expect(await v.page.getByTestId('de-comments-toggle').count()).toBe(0)
    await v.page.keyboard.press(process.platform === 'darwin' ? 'Meta+Alt+KeyM' : 'Control+Alt+KeyM')
    await v.page.evaluate(() => window.__ctl.toggleComments(true))
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('.de-cm-panel, .de-cm-draft, .de-cm-pop').count()).toBe(0)
    expect(v.errors).toEqual([])
  }
})

test('Download as the format of the open Markdown or .html file is the file Save writes, and is not a save (#700)', async () => {
  const md = '# Notes\n\nPress <kbd>Ctrl</kbd>.\n\n> A quote.\n\n---\n\n* one\n* two\n'
  const html = '<html>\n<body>\n  <form><label class="k">Name</label></form>\n  <p>two</p>\n</body>\n</html>\n'
  for (const [name, src, label, id, word] of [['a.md', md, 'Markdown', 'text:md', 'quote'], ['a.html', html, 'Web page', 'html', 'two']] as const) {
    const v = await viewer({ onSave: true, editable: true, controller: true }, { wait: false })
    await v.page.evaluate(([text, n]) => window.__setProps({ src: new Blob([text!]), name: n }), [src, name] as const)
    await v.ready('docx')
    await v.edit()
    const menu = () => v.downloadAs(label)
    expect((await menu()).text).toBe(src)

    await v.selectText(word, 'end')
    await v.page.keyboard.type('!')
    await v.page.waitForFunction((t) => document.querySelector('.de-pages')!.textContent!.includes(t), `${word}!`)
    const want = src.replace(word, `${word}!`)
    const got = await menu()
    expect(got.name).toBe(name)
    expect(got.text).toBe(want)
    expect((await v.download(() => v.page.evaluate((id) => window.__ctl.fileAction(id), id))).text).toBe(want)
    expect((await v.events('save')).length).toBe(0)
    expect(await v.page.evaluate(() => window.__ctl.snapshot().dirty)).toBe(true)
    await v.page.evaluate(() => window.__ctl.save())
    expect(Buffer.from((await v.waitEvent('save')).b64 as string, 'base64').toString('utf8')).toBe(want)
    expect(v.errors).toEqual([])
  }
})

test('an HTML file: the alternative text of a picture changed, the rest of its element stays (#1162)', async () => {
  const src = '<p>a <img src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAGQAAABkCAIAAAD/gAIDAAAAkUlEQVR4nO3QQQ3AIADAQMDb/GuYB/KkJPcvmpW5z7F3B/6tAq0CrQKtAq0CrQKtAq0CrQKtAq0CrQKtAq0CrQKtAq0CrQKtAq0CrQKtAq0CrQKtAq0CrQKtAq0CrQKtAq0CrQKtAq0CrQKtAq0CrQKtAq0CrQKtAq0CrQKtAq0CrQKtAq0CrQKtAq0C7QEFXQE/fMS5pwAAAABJRU5ErkJggg==" alt="old" title="T" class="c" id="i" data-x="1"> b</p>\n'
  const v = await viewer({ onSave: true, editable: true }, { wait: false })
  await v.page.evaluate((t) => window.__setProps({ src: new Blob([t]), name: 'a.html' }), src)
  await v.ready('docx')
  await v.page.locator('.de-page img').click()
  await v.btn('Alt text').click()
  await v.page.locator('.de-dialog input, .de-dialog textarea').fill('new')
  await v.page.locator('.de-dialog button', { hasText: /OK|Save|Apply/ }).click()
  await v.page.waitForFunction(() => document.querySelector('.de-page img')?.getAttribute('alt') === 'new')
  await v.menu('Save')
  expect(Buffer.from((await v.waitEvent('save')).b64 as string, 'base64').toString()).toBe(src.replace('alt="old"', 'alt="new"'))
  expect(v.errors).toEqual([])
})

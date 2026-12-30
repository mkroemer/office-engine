/** Find, the comments panel and the web page reach the text outside the body's own paragraphs (#286, #351, #402) */
import { expect, test } from 'bun:test'
import { placesDocx } from '../test/docx-places-builder'
import { bareDocx, para, wordPart } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

async function open(editable: boolean, extra = '', doc?: Blob): Promise<Viewer> {
  const blob = doc ?? (await placesDocx(extra))
  const v = await viewer({ editable }, { viewport: { width: 1200, height: 900 } })
  await v.page.evaluate((bytes) => window.__setProps({ src: new Uint8Array(bytes), name: 'places.docx' }), [...new Uint8Array(await blob.arrayBuffer())])
  await v.ready('docx')
  return v
}

const count = (v: Viewer) => v.page.locator('.de-find-count').textContent()

async function find(v: Viewer, q: string) {
  if (!(await v.page.locator('.de-find').count())) {
    await v.page.locator('.de-page').first().click()
    await v.page.keyboard.press('ControlOrMeta+f')
  }
  await v.page.locator('.de-find input').first().fill(q)
}

/** the text of the current match, and whether it is in the view */
const current = (v: Viewer) =>
  v.page.evaluate(() => {
    const r = [...(CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights.get('de-find-cur') ?? []][0]
    if (!r) return null
    const b = r.getBoundingClientRect()
    const el = r.startContainer.parentElement!
    return { text: r.toString(), seen: b.top >= 0 && b.bottom <= innerHeight, in: el.closest('.de-hf') ? 'hf' : el.closest('.de-tbox') ? 'box' : 'body', page: (el.closest('.de-page') as HTMLElement).dataset.page }
  })

for (const editable of [true, false])
  test(`Find sees every place with text (${editable ? 'editing' : 'reading'})`, async () => {
    const v = await open(editable)
    for (const [q, where] of [['BODYWORD', 'body'], ['TEXTBOXWORD', 'box'], ['BOXCELL', 'box'], ['NESTEDWORD', 'body'], ['HEADERWORD', 'hf'], ['HEADERBOXWORD', 'hf'], ['FOOTERWORD', 'hf']] as const) {
      await find(v, q)
      await v.page.waitForFunction(() => document.querySelector('.de-find-count')?.textContent === '1 / 1')
      await v.page.locator('.de-find input').first().press('Enter')
      // (highlighted at once, scrolled to some frames later)
      await v.page.waitForFunction((q) => {
        const r = [...(CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights.get('de-find-cur') ?? []][0]
        const b = r?.getBoundingClientRect()
        return r?.toString() === q && b!.top >= 0 && b!.bottom <= innerHeight
      }, q)
      expect(await current(v)).toEqual({ text: q, seen: true, in: where, page: '1' })
    }
    // text of notes is not shown, so it is not found
    await find(v, 'FOOTNOTEWORD')
    expect(await count(v)).toBe('0 / 0')
    expect(v.errors).toEqual([])
  })

test('a header is one match however many pages show it, shown on the page in view', async () => {
  const v = await open(true, Array.from({ length: 150 }, (_, i) => para(`Filler ${i}`)).join(''))
  await find(v, 'HEADERWORD')
  await v.page.waitForFunction(() => document.querySelector('.de-find-count')?.textContent === '1 / 1')
  await v.page.locator('.de-scroll').evaluate((el) => (el.scrollTop = el.scrollHeight / 2))
  await v.page.waitForTimeout(300)
  await v.page.locator('.de-find input').first().press('Enter')
  await v.page.waitForFunction(() => [...(CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights.get('de-find-cur') ?? []].length === 1)
  await v.page.waitForFunction(() => {
    const b = [...(CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights.get('de-find-cur')!][0].getBoundingClientRect()
    return b.top >= 0 && b.bottom <= innerHeight
  })
  const at = (await current(v))!
  expect([at.in, at.seen]).toEqual(['hf', true])
  expect(Number(at.page)).toBeGreaterThan(1)
  expect(v.errors).toEqual([])
})

test('Replace all leaves what is outside the editable text, and says how many that is', async () => {
  const v = await open(true)
  await find(v, 'WORD')
  await v.page.waitForFunction(() => /\/ 8$/.test(document.querySelector('.de-find-count')?.textContent ?? ''))
  await v.page.getByRole('button', { name: 'Replace', exact: true }).click()
  await v.page.locator('.de-find input').nth(1).fill('TERM')
  await v.page.locator('.de-find').getByRole('button', { name: 'All', exact: true }).click()
  // (BODY, LINK, BOLD replaced; the box, the nested table, the header, its box and the footer not: 8 in all)
  await v.page.waitForFunction(() => document.body.textContent!.includes('BODYTERM'))
  await expect(v.page.getByText(/matches were not replaced/).textContent()).resolves.toStartWith('5 matches')
  await v.page.waitForFunction(() => /\/ 5$/.test(document.querySelector('.de-find-count')?.textContent ?? ''))
  expect(await v.page.locator('.de-page').first().textContent()).toContain('NESTEDWORD')
  expect(v.errors).toEqual([])
})

test('Replace, pressed to the end, passes over what it cannot change and changes the rest once', async () => {
  const v = await open(true)
  await find(v, 'WORD')
  await v.page.waitForFunction(() => /\/ 8$/.test(document.querySelector('.de-find-count')?.textContent ?? ''))
  await v.page.getByRole('button', { name: 'Replace', exact: true }).click()
  await v.page.locator('.de-find input').nth(1).fill('TERM')
  const one = v.page.locator('.de-find').getByRole('button', { name: 'Replace', exact: true }).last()
  for (let i = 0; i < 12; i++) {
    await one.click()
    await v.page.waitForTimeout(100)
  }
  await v.page.waitForFunction(() => /\/ 5$/.test(document.querySelector('.de-find-count')?.textContent ?? ''))
  const body = (await v.page.locator('.de-page').first().textContent())!
  for (const word of ['BODYTERM', 'LINKTERM', 'BOLDTERM', 'TEXTBOXWORD', 'NESTEDWORD']) expect(body).toContain(word)
  // only what stays is left: Replace stays where it is, and says how many that is
  const at = await count(v)
  await one.click()
  await expect(v.page.getByText(/matches were not replaced/).textContent()).resolves.toStartWith('5 matches')
  expect(await count(v)).toBe(at)
  expect(v.errors).toEqual([])
})

const t = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`
const gone = (x: string) => `<w:del w:id="7" w:author="A"><w:r><w:delText xml:space="preserve">${x}</w:delText></w:r></w:del>`
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
const rel = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${REL}${type}" Target="${target}"/>`
const part = (name: string, type: string) => `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml"/>`
const table = (inner: string) => `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl>`

test('with tracked changes, Find reads across deleted text in a header and in a table inside a table', async () => {
  const tracked = (w: string) => `<w:p>${t(`${w}one`)}${gone('XXX')}${t('two')}</w:p>`
  const doc = await bareDocx(tracked('body') + table(table(tracked('nest')) + para('')) + para('end'), {
    sectPr: '<w:headerReference w:type="default" r:id="rIdH"/>',
    files: { 'word/header1.xml': wordPart('hdr', tracked('head')) },
    rels: rel('rIdH', 'header', 'header1.xml'),
    types: part('header1', 'header'),
  })
  const v = await open(true, '', doc)
  await find(v, 'onetwo')
  await v.page.waitForFunction(() => document.querySelector('.de-find-count')?.textContent === '1 / 3')
  for (let i = 0; i < 3; i++) {
    await v.page.locator('.de-find input').first().press('Enter')
    await v.page.waitForFunction((n) => document.querySelector('.de-find-count')?.textContent === `${n} / 3`, (i % 3) + 1)
    await v.page.waitForFunction(() => [...(CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights.get('de-find-cur') ?? []].map(String).join('') === 'oneXXXtwo')
  }
  expect(v.errors).toEqual([])
})

test('typing while Find is open: the matches follow, the typed text stays where the caret is', async () => {
  const v = await open(true)
  await find(v, 'TYPEDWORD')
  expect(await count(v)).toBe('0 / 0')
  // (a click right of a paragraph's text puts the caret at its end)
  const atEnd = async (text: string) => {
    const el = v.page.locator('.de-page [data-pa]', { hasText: text }).last()
    await el.click({ position: { x: (await el.boundingBox())!.width - 3, y: 5 } })
  }
  await atEnd('Body end.')
  await v.page.keyboard.type(' TYPEDWORD TYPEDWORD', { delay: 10 })
  await v.page.waitForFunction(() => /\/ 2$/.test(document.querySelector('.de-find-count')?.textContent ?? ''))
  await v.page.waitForFunction(() => document.body.textContent!.replace(/\s/g, ' ').includes('Body end. TYPEDWORD TYPEDWORD'))
  // typing goes on after Find went to a match that is only shown: nothing typed is put into the old match
  await find(v, 'HEADERWORD')
  await v.page.locator('.de-find input').first().press('Enter')
  await atEnd('TYPEDWORD')
  await v.page.keyboard.type('!')
  await v.page.waitForFunction(() => document.body.textContent!.replace(/\s/g, ' ').includes('TYPEDWORD TYPEDWORD!'))
  expect(await count(v)).toBe('1 / 1')
  expect(v.errors).toEqual([])
})

test('first and even page headers of several sections are each found, on a page that shows them', async () => {
  const head = (n: string) => wordPart('hdr', para(n))
  const names = ['FIRSTone', 'ODDone', 'EVENone', 'ODDtwo']
  const refs = (kind: string, i: number) => `<w:headerReference w:type="${kind}" r:id="rIdH${i}"/>`
  const pages = (w: string) => Array.from({ length: 150 }, (_, i) => para(`${w} ${i}`)).join('')
  const doc = await bareDocx(pages('a') + `<w:p><w:pPr><w:sectPr>${refs('first', 0)}${refs('default', 1)}${refs('even', 2)}<w:titlePg/></w:sectPr></w:pPr></w:p>` + pages('b'), {
    sectPr: refs('default', 3),
    settings: '<w:evenAndOddHeaders/>',
    files: Object.fromEntries(names.map((n, i) => [`word/header${i}.xml`, head(n)])),
    rels: names.map((_, i) => rel(`rIdH${i}`, 'header', `header${i}.xml`)).join(''),
    types: names.map((_, i) => part(`header${i}`, 'header')).join(''),
  })
  const v = await open(true, '', doc)
  for (const [i, q] of names.entries()) {
    await find(v, q)
    await v.page.waitForFunction(() => document.querySelector('.de-find-count')?.textContent === '1 / 1')
    await v.page.locator('.de-find input').first().press('Enter')
    await v.page.waitForFunction((q) => {
      const r = [...((CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights.get('de-find-cur') ?? [])][0]
      const b = r?.getBoundingClientRect()
      return r?.toString() === q && b!.top >= 0 && b!.bottom <= innerHeight
    }, q)
    const page = Number((await current(v))!.page)
    expect([q, i === 0 ? page === 1 : i === 2 ? page % 2 === 0 : page > 1]).toEqual([q, true])
  }
  expect(v.errors).toEqual([])
})

test('the comments panel lists every thread and goes to it; outside the body it is not answered or deleted', async () => {
  const v = await open(true)
  await v.page.getByRole('button', { name: /^Comments/ }).first().click()
  const cards = v.page.locator('.de-cm-card[data-thread]')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-cm-card[data-thread]').length === 5)
  expect(await v.page.locator('.de-cm-card[data-thread] .de-cm-text').allTextContents()).toEqual(['body', 'text box', 'nested table', 'header', 'footnote'].map((w) => `On the ${w}`))
  expect(await v.page.locator('.de-cm-where').allTextContents()).toEqual(['In a text box', 'In the header', 'In a footnote'])
  for (const [i, open] of [[2, true], [3, false], [4, false]] as const) {
    await cards.nth(i).click()
    expect(await cards.nth(i).getByRole('textbox').count()).toBe(open ? 1 : 0)
    expect(await cards.nth(i).getByText('cannot be answered or deleted').count()).toBe(open ? 0 : 1)
    await cards.nth(i).getByRole('button', { name: /Resolve thread/ }).waitFor()
  }
  expect(v.errors).toEqual([])
})

test('the web page lists the notes after its pages, each reference leading to its note and back', async () => {
  const v = await open(false)
  const file = await v.downloadAs('Web page')
  const html = file.text ?? new TextDecoder().decode(file.bytes)
  for (const word of ['FOOTNOTEWORD', 'ENDNOTEWORD', 'HEADERWORD', 'FOOTERWORD', 'NESTEDWORD', 'TEXTBOXWORD']) expect(html).toContain(word)
  for (const key of ['foot-1', 'end-1']) {
    expect(html).toContain(`id="noteref-${key}"`)
    expect(html).toContain(`href="#note-${key}"`)
    expect(html).toContain(`id="note-${key}"`)
    expect(html).toContain(`href="#noteref-${key}"`)
  }
  expect(v.errors).toEqual([])
})

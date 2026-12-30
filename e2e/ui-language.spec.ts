/** The language of the interface: said to the browser, and in the names of keys (#378) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { writeZip } from '../src/core/zipwrite'
import { bareDocx, para } from '../test/docx-builder'
import { linesPdf } from '../test/pdf-builder'
import { book, rows } from '../test/xlsx-builder'
import { SAMPLES, useBrowser, viewer, type Params, type Viewer } from './harness'

useBrowser()

/** every tooltip and accessible name on the page */
const labels = (v: Viewer) =>
  v.page.evaluate(() => [...document.querySelectorAll('.de-root [title], .de-root [aria-label]')].flatMap((e) => [e.getAttribute('title'), e.getAttribute('aria-label')]).filter((x): x is string => !!x))
const ENGLISH = /\b(?:Ctrl|Shift|Enter)\b/

describe('#378 German interface', () => {
  test.if(process.platform !== 'darwin')('the keys have their German names, in tooltips and menus', async () => {
    for (const file of ['sample.docx', 'sample.xlsx', 'sample.pptx']) {
      const v = await viewer({ src: `samples/${file}`, editable: true, onSave: true, texts: 'de', locale: 'de-DE' }, { viewport: { width: 1700, height: 1000 } })
      await v.page.locator('.de-ebar').waitFor()
      const all = await labels(v)
      expect(all).toContain('Rückgängig (Strg+Z)')
      expect(all).toContain('Kopie speichern (Strg+S)')
      expect(all.filter((l) => ENGLISH.test(l))).toEqual([])
      if (file === 'sample.docx') {
        await v.page.locator('.de-page .de-p', { hasText: 'Quarterly Report' }).last().click({ button: 'right' })
        const hints = await v.page.locator('.de-ctx-hint').allInnerTexts()
        expect(hints).toContain('Strg+Umschalt+V')
        expect(hints.filter((l) => ENGLISH.test(l))).toEqual([])
      }
      expect(v.errors).toEqual([])
    }
  })
})

// ---- whose text is in which language: every text on the page is read, so that a new part of the viewer without its `lang` fails here

/** a word that is in every text of the files below, and in none of the viewer's */
const MARK = 'Qz'
const MOD = process.platform === 'darwin' ? 'Meta' : 'Control'

const docx = () =>
  bareDocx([para('Qz heading', '<w:pStyle w:val="H1"/>'), para('Qz text of the document', '<w:pStyle w:val="Own"/>'), para('Qz more text')].join(''), {
    styles: '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:qFormat/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style><w:style w:type="paragraph" w:customStyle="1" w:styleId="Own"><w:name w:val="Qz style"/><w:qFormat/></w:style>',
  })
const xlsx = () =>
  book({
    sheets: [
      {
        name: 'Qz sheet',
        rows: rows([['Qz item', 'Qz list', 'Qz link'], ['Qz pens', 'Qz one', { f: 'HYPERLINK("https://site.test/Qz","Qz site")', v: 'Qz site' }], ['Qz ink', 'Qz two', null], [{ s: 0 }, null, null]]),
        tail: '<autoFilter ref="A1:B4"/><dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="B2"><formula1>"Qz one,Qz two"</formula1></dataValidation></dataValidations>',
      },
      { name: 'Qz other', rows: rows([['Qz']]) },
    ],
  })
/** the sample presentation with other texts */
const pptx = async () => {
  const zip = await ZipArchive.open(new BlobSource(new Blob([new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`))])))
  const parts = new Map<string, string | Uint8Array>()
  for (const { name } of zip.list()) {
    const slide = /^ppt\/slides\/slide\d+\.xml$/.test(name)
    parts.set(name, slide ? (await zip.text(name)).replace(/<a:t>[^<]+<\/a:t>/g, '<a:t>Qz text</a:t>').replace(/ descr="[^"]*"/g, ' descr="Qz picture"') : await zip.bytes(name))
  }
  return writeZip(parts, 'application/vnd.openxmlformats-officedocument.presentationml.presentation')
}

async function open(file: Blob, type: string, params: Params = {}) {
  const url = `gen/language.${type}`
  const body = Buffer.from(await file.arrayBuffer())
  const v = await viewer(
    { src: url, name: `Qz file.${type}`, editable: true, onSave: true, texts: 'de', locale: 'de-DE', me: 'Qz Ann', people: true, ...params },
    { viewport: { width: 1700, height: 1000 }, setup: async (v) => void (await v.page.route(`**/${url}`, (r) => r.fulfill({ body }))) },
  )
  if (params.editable !== false) await v.page.locator('.de-ebar').waitFor()
  await pageLang(v, 'fr')
  return v
}
const pageLang = (v: Viewer, lang: string) => v.page.evaluate((l) => (l ? void (document.documentElement.lang = l) : document.documentElement.removeAttribute('lang')), lang)

/**
 * What is in the wrong language: `text of the document` in that of the interface, or a text of the viewer in another. A
 * name of the document in a list of the viewer may say that its language is not known (`lang=""`), other text of it has
 * the one of the page. A label on an element that holds text of the document has the language of that text: `LABELS`,
 * all there are.
 */
const LABELS = ['aside.de-cm-panel aria-label', 'nav.de-outline aria-label', 'textarea.de-cm-compose aria-label', 'textarea.de-cm-compose placeholder', 'textarea.de-fx-val aria-label', 'textarea.de-cell-sink aria-label', 'textarea.de-cell-edit aria-label', 'div.de-pdf-page aria-label', 'div.de-listcard aria-label', 'div.de-filtercard aria-label', 'div.de-thumbs aria-label', 'div.de-thumb aria-label']
const wrong = (v: Viewer, page = 'fr') =>
  v.page.evaluate(
    ([mark, page, labels]) => {
      const LISTS = '.de-dd, .de-dd-pop, .de-ctx, .de-dialog, .de-linkcard'
      const said = (e: Element) => e.closest('[lang]')?.getAttribute('lang') ?? ''
      const name = (e: Element) => `${e.tagName.toLowerCase()}.${String(e.getAttribute('class') ?? '').split(' ')[0] || String(e.parentElement?.getAttribute('class')).split(' ')[0]}`
      const bad = new Set<string>()
      let ours = 0
      let theirs = 0
      const look = (e: Element, text: string, what: string) => {
        if (!/\p{L}{2}/u.test(text) || e.closest('.de-badge, [aria-hidden=true], style, script')) return
        const own = text.includes(mark)
        if (own) theirs++
        else ours++
        const lang = said(e)
        if (own ? lang === page || (lang === '' && !!e.closest(LISTS)) : lang === 'de-DE' || (lang === 'en' && !!e.closest('.de-fassist, .de-foffer'))) return
        // (a font's name is of no language)
        if (!own && ((labels as readonly string[]).includes(`${name(e)} ${what}`) || (lang === '' && e.hasAttribute('lang') && !!e.closest('.de-dd, .de-dd-pop')))) return
        bad.add(`${name(e)} ${what} "${text.trim().slice(0, 40)}" is "${lang}"`)
      }
      const root = document.querySelector('.de-root')!
      const walk = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
      for (let n = walk.nextNode(); n; n = walk.nextNode()) look(n.parentElement!, n.nodeValue!, 'text')
      for (const e of root.querySelectorAll('*'))
        for (const a of ['title', 'aria-label', 'placeholder', 'alt', 'data-placeholder', 'value']) {
          const x = a === 'value' ? (e.matches('textarea') ? (e as HTMLTextAreaElement).value : null) : e.getAttribute(a)
          if (x) look(e, x, a)
        }
      return { bad: [...bad], ours: ours > 5, theirs: theirs > 1 }
    },
    [MARK, page, LABELS] as const,
  )
const RIGHT = { bad: [], ours: true, theirs: true }

describe('#378 the language of each text', () => {
  test('a document: outline, comments, menus, dialogs', async () => {
    const v = await open(await docx(), 'docx')
    const check = async (step: string) => expect({ step, ...(await wrong(v)) }).toEqual({ step, ...RIGHT })
    await v.selectText('Qz more text')
    await v.page.keyboard.press(`${MOD}+Alt+KeyM`)
    await v.page.locator('.de-cm-draft textarea').waitFor()
    await check('a new comment')
    await v.page.keyboard.type('Qz comment')
    await v.page.keyboard.press('Enter')
    await v.page.locator('.de-cm-card[data-thread]').waitFor()
    await v.page.locator('.de-ebar button[title="Navigationsbereich"]').click()
    await v.page.locator('.de-outline-item').waitFor()
    await check('outline and a thread')
    await v.selectText('Qz text of')
    await v.page.locator('.de-ebar .de-dd').first().click()
    await v.page.locator('.de-dd-opt', { hasText: 'Qz style' }).waitFor()
    await check('the list of styles')
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-file').click()
    await check('the File menu')
    await v.page.locator('.de-dd-opt', { hasText: 'Dokumenteigenschaften' }).click()
    await v.page.locator('.de-details').waitFor()
    await check('the details')
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-page .de-p', { hasText: 'Qz more' }).click({ button: 'right' })
    await v.page.locator('.de-ctx button', { hasText: 'Formatvorlage an Auswahl' }).hover()
    await check('the right-click menu')
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press(`${MOD}+f`)
    await v.page.locator('.de-find').waitFor()
    await check('Find')
    // the page's language is changed, and taken away
    await pageLang(v, 'it')
    expect(await wrong(v, 'it')).toMatchObject({ bad: [] })
    await pageLang(v, '')
    expect(await wrong(v, '')).toMatchObject({ bad: [] })
    expect(v.errors).toEqual([])
  })

  test('a workbook: formula bar, sheet names, cards, functions', async () => {
    const v = await open(await xlsx(), 'xlsx')
    const check = async (step: string) => expect({ step, ...(await wrong(v)) }).toEqual({ step, ...RIGHT })
    const grid = (await v.page.locator('.de-grid').boundingBox())!
    const cell = (r: number, c: number) => v.page.mouse.click(grid.x + 46 + 30 + c * 74, grid.y + 22 + 9 + r * 20)
    await cell(1, 0)
    await v.page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>('.de-fx-val')?.value === 'Qz pens')
    await check('a cell')
    await v.page.keyboard.press(`${MOD}+Alt+KeyM`)
    await v.page.keyboard.type('Qz comment')
    await v.page.keyboard.press('Enter')
    await v.page.locator('.de-cm-card[data-thread]').waitFor()
    await check('a comment')
    await v.page.locator('.de-filter-btn').first().click()
    await v.page.locator('.de-filtercard-item', { hasText: 'Qz ink' }).waitFor()
    await check('the filter')
    await v.page.keyboard.press('Escape')
    await cell(1, 1)
    await v.page.locator('.de-list-btn').click()
    await v.page.locator('.de-listcard-item').first().waitFor()
    await check('the list of a cell')
    await v.page.keyboard.press('Escape')
    await cell(1, 2)
    await v.page.locator('.de-linkcard').waitFor()
    await check('a link')
    await cell(3, 0)
    await v.page.keyboard.type('="Qz"&SU')
    await v.page.locator('.de-fassist').waitFor()
    await check('functions')
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-tab', { hasText: 'Qz other' }).click({ button: 'right' })
    await v.page.locator('.de-ctx').waitFor()
    await check('the menu of a sheet')
    expect(v.errors).toEqual([])
  })

  test('a workbook that is only read', async () => {
    const v = await open(await xlsx(), 'xlsx', { editable: false, allowEdit: false })
    await v.page.waitForFunction(() => document.querySelector('.de-fx-val')?.textContent === 'Qz item')
    expect(await wrong(v)).toEqual(RIGHT)
  })

  test('slides, an empty one, and the presentation', async () => {
    const v = await open(await pptx(), 'pptx')
    const check = async (step: string) => expect({ step, ...(await wrong(v)) }).toEqual({ step, ...RIGHT })
    await check('slides')
    await v.page.locator('.de-slide-frame [data-top]').first().click()
    await v.page.keyboard.press(`${MOD}+Alt+KeyM`)
    await v.page.keyboard.type('Qz comment')
    await v.page.keyboard.press('Enter')
    await v.page.locator('.de-cm-card[data-thread]').waitFor()
    await check('a comment')
    await v.page.locator('.de-slide-frame').first().click({ button: 'right', position: { x: 5, y: 5 } })
    await v.page.locator('.de-ctx').waitFor()
    await check('the right-click menu')
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-scroll').click({ position: { x: 3, y: 3 } })
    await v.page.keyboard.press(`${MOD}+m`)
    await v.page.locator('.de-slide-frame [data-placeholder]').first().waitFor()
    await check('a new slide')
    await v.page.keyboard.press('F5')
    await v.page.locator('.de-present .de-slide-inner').waitFor()
    await check('the presentation')
    expect(await v.page.locator('.de-present .de-slide-inner').evaluate((e) => e.closest('[lang]')!.getAttribute('lang'))).toBe('fr')
    await v.page.keyboard.press('End')
    await v.page.keyboard.press('ArrowRight')
    await v.page.locator('.de-present-end').waitFor()
    await check('its end')
    expect(v.errors).toEqual([])
  })

  test('a PDF file, and the controls a host places itself', async () => {
    const pdf = new TextDecoder('latin1').decode(linesPdf(2)).replaceAll('line of', 'Qzne of')
    const v = await open(new Blob([Uint8Array.from(pdf, (c) => c.charCodeAt(0))]), 'pdf', { editable: false })
    expect(await wrong(v)).toEqual(RIGHT)
    const h = await open(await docx(), 'docx', { headless: true, chrome: true, editable: false })
    await h.page.locator('#host-chrome .de-outline-item').waitFor()
    const lang = (sel: string) => h.page.locator(`#host-chrome ${sel}`).first().evaluate((e) => e.closest('[lang]')?.getAttribute('lang'))
    expect([await lang('.de-ctl-zoom'), await lang('.de-ctl-status'), await lang('.de-outline-item')]).toEqual(['de-DE', 'de-DE', 'fr'])
  })

  test('without texts of its own the interface is English; a table that does not say its language says none', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, locale: 'de-DE' })
    const bar = v.page.locator('.de-ebar')
    await bar.waitFor()
    expect(await bar.getAttribute('lang')).toBe('en')
    await v.page.evaluate(() => window.__setProps({ strings: { ...window.__german, locale: undefined } }))
    await v.page.waitForFunction(() => !document.querySelector('.de-ebar')!.hasAttribute('lang'))
    await v.page.evaluate(() => window.__setProps({ strings: window.__german }))
    await v.page.waitForFunction(() => document.querySelector('.de-ebar')!.getAttribute('lang') === 'de-DE')
  })
})

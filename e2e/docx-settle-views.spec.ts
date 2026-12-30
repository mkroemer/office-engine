/** After Accept all / Reject all and their Undo, all that the view shows is what the file it saves shows */
import { expect, test } from 'bun:test'
import { bareDocx, wordPart } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const by = (id: number) => `w:id="${id}" w:author="Ann" w:date="2024-01-01T00:00:00Z"`
let n = 100
const t = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`
const ins = (s: string) => `<w:ins ${by(++n)}>${t(s)}</w:ins>`
const del = (s: string) => `<w:del ${by(++n)}><w:r><w:delText xml:space="preserve">${s}</w:delText></w:r></w:del>`
/** a paragraph with a word put in and one taken out */
const changed = (of: string) => `<w:p>${t(`${of} `)}${ins(`${of}-new `)}${del(`${of}-old`)}</w:p>`
const mark = (id: number, kind = 'footnote') => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Reference w:id="${id}"/></w:r>`
const note = (id: number, body: string, kind = 'footnote') => `<w:${kind} w:id="${id}">${body}</w:${kind}>`
const noteText = (of: string, kind = 'footnote') => `<w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Ref/></w:r>${t(` ${of} `)}${ins(`${of}-new `)}${del(`${of}-old`)}</w:p>`
const box = `<w:r><w:pict><v:shape id="s1" type="#_x0000_t202" style="width:200pt;height:60pt"><v:textbox><w:txbxContent>${changed('Box')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
const commented = (s: string) => `<w:commentRangeStart w:id="0"/>${t(s)}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>`

const BODY =
  changed('Body') +
  `<w:p>${t('First')}${mark(1)}${t(' second')}${mark(1, 'endnote')}${t(' third ')}<w:del ${by(++n)}>${mark(2)}</w:del><w:ins ${by(++n)}>${mark(3)}</w:ins></w:p>` +
  `<w:p>${commented('Commented words')}</w:p>` +
  `<w:p>${box}</w:p>` +
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${changed('Cell')}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${changed('Inner')}</w:tc></w:tr></w:tbl><w:p/></w:tc></w:tr></w:tbl>` +
  `<w:p>${t('Last')}</w:p>`

function file() {
  return bareDocx(BODY, {
    files: {
      'word/footnotes.xml': wordPart('footnotes', note(1, noteText('Foot')) + note(2, noteText('Gone')) + note(3, noteText('Came'))),
      'word/endnotes.xml': wordPart('endnotes', note(1, noteText('End', 'endnote'), 'endnote')),
      'word/comments.xml': wordPart('comments', `<w:comment w:id="0" w:author="Ann" w:date="2024-01-01T00:00:00Z">${changed('See')}</w:comment>`),
      'word/header1.xml': wordPart('hdr', changed('Head')),
      'word/footer1.xml': wordPart('ftr', changed('Foot-of-page')),
    },
    rels:
      `<Relationship Id="rFn" Type="${R}/footnotes" Target="footnotes.xml"/><Relationship Id="rEn" Type="${R}/endnotes" Target="endnotes.xml"/>` +
      `<Relationship Id="rCm" Type="${R}/comments" Target="comments.xml"/><Relationship Id="rHd" Type="${R}/header" Target="header1.xml"/><Relationship Id="rFt" Type="${R}/footer" Target="footer1.xml"/>`,
    types: ['header', 'footer'].map((k) => `<Override PartName="/word/${k}1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${k}+xml"/>`).join(''),
    sectPr: '<w:headerReference w:type="default" r:id="rHd"/><w:footerReference w:type="default" r:id="rFt"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>',
  })
}

const url = (b: Buffer) => `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b.toString('base64')}`
const open = async (b: Buffer) => {
  const v = await viewer({ src: url(b), name: 'every.docx', onSave: true }, { viewport: { width: 1200, height: 2000 } })
  await v.page.waitForTimeout(900)
  return v
}

/** what is on the screen: each part of the pages, the comments, the word count */
async function shows(v: Viewer) {
  const panel = v.page.locator('.de-cm-panel')
  if (!(await panel.count())) await v.page.locator('[data-testid="de-comments-toggle"]').click()
  await v.page.waitForTimeout(900)
  const read = await v.page.evaluate(() => {
    const text = (sel: string) => [...document.querySelectorAll(sel)].map((e) => e.textContent!.replace(/[\u200b\ufeff]/g, '')).filter(Boolean)
    return {
      body: text('.de-pages .de-page-body .de-p'),
      notes: text('.de-pages .de-page-notes .de-p'),
      hf: text('.de-pages .de-hf .de-p'),
      marks: document.querySelectorAll('.de-pages [data-tc]').length,
      comments: text('.de-cm-panel .de-cm-card .de-cm-text'),
      quotes: text('.de-cm-panel .de-cm-card .de-cm-quote'),
    }
  })
  return { ...read, status: (await v.status()).replace(/ \d+ [KM]B$/, '') }
}

async function reopened(v: Viewer) {
  const w = await open((await v.save()).bytes)
  const out = await shows(w)
  await w.page.close()
  return out
}

for (const accept of [true, false])
  test(`${accept ? 'Accept' : 'Reject'} all, Undo and Redo show what the file has, in every part`, async () => {
    const v = await open(Buffer.from(await (await file()).arrayBuffer()))
    await v.edit()
    const before = await shows(v)
    expect(before.notes.join()).toContain('Foot-old')
    expect(before.comments.join()).toContain('See')
    await v.pick('Review changes', `${accept ? 'Accept' : 'Reject'} all changes`)
    const after = await shows(v)
    expect(after).toEqual(await reopened(v))
    expect(after.marks).toBe(0)
    await v.page.locator('button[aria-label^="Undo"]').first().click()
    const undone = await shows(v)
    expect(undone).toEqual(before)
    await v.page.locator('button[aria-label^="Redo"]').first().click()
    expect(await shows(v)).toEqual(after)
    expect(v.errors).toEqual([])
  }, 90_000)

test('a comment being edited as the changes are decided is saved with the text decided', async () => {
  const v = await open(Buffer.from(await (await file()).arrayBuffer()))
  await v.page.evaluate((src) => window.__setProps({ src, name: 'every.docx', onSave: true, comments: { open: true, user: { name: 'Ann' } } } as never), url(Buffer.from(await (await file()).arrayBuffer())))
  await v.page.waitForTimeout(900)
  await v.edit()
  await v.page.locator('.de-cm-card[data-thread]').first().click()
  await v.page.locator('.de-cm-panel button[aria-label="More actions"]').first().click()
  await v.page.getByText('Edit', { exact: true }).last().click()
  const boxed = v.page.locator('.de-cm-panel textarea').first()
  expect(await boxed.inputValue()).toBe('See See-new ')
  await v.pick('Review changes', 'Reject all changes')
  await v.page.waitForTimeout(900)
  expect(await boxed.inputValue()).toBe('See See-old')
})

/** each page's text and notes (all pages scrolled through: only those near the view are drawn) */
async function pages(v: Viewer) {
  const seen: Record<string, string[]> = {}
  for (let top = 0; ; top += 1500) {
    const more = await v.page.evaluate(async (y) => {
      const sc = document.querySelector('.de-scroll')!
      sc.scrollTop = y
      await new Promise((r) => setTimeout(r, 150))
      return y < sc.scrollHeight - sc.clientHeight
    }, top)
    Object.assign(
      seen,
      await v.page.evaluate(() =>
        Object.fromEntries([...document.querySelectorAll<HTMLElement>('.de-pages .de-page')].map((p) => [p.dataset.page!, [...p.querySelectorAll('.de-page-body .de-p, .de-page-notes .de-p')].map((e) => e.textContent!.replace(/[\u200b\ufeff]/g, '')).filter(Boolean)])),
      ),
    )
    if (!more) break
  }
  await v.page.evaluate(() => void (document.querySelector('.de-scroll')!.scrollTop = 0))
  await v.page.waitForTimeout(300)
  return Object.values(seen)
}

test('a note carried over pages is as high as it is after the decision, and after Undo', async () => {
  // a note of 120 paragraphs, two of three put in or taken out whole
  const line = (i: number) => {
    const k = i % 3
    const text = `Note line ${i}`
    const pr = k ? `<w:pPr><w:rPr><w:${k === 1 ? 'ins' : 'del'} ${by(++n)}/></w:rPr></w:pPr>` : ''
    const ref = i ? '' : '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>'
    return `<w:p>${pr}${ref}${k === 1 ? ins(text) : k === 2 ? del(text) : t(text)}</w:p>`
  }
  const blob = await bareDocx(`<w:p>${t('Calls it')}${mark(1)}</w:p>${Array.from({ length: 30 }, (_, i) => `<w:p>${t(`Body line ${i}`)}</w:p>`).join('')}`, {
    files: { 'word/footnotes.xml': wordPart('footnotes', note(1, Array.from({ length: 120 }, (_, i) => line(i)).join(''))) },
    rels: `<Relationship Id="rFn" Type="${R}/footnotes" Target="footnotes.xml"/>`,
  })
  const v = await open(Buffer.from(await blob.arrayBuffer()))
  await v.edit()
  const before = await pages(v)
  await v.pick('Review changes', 'Accept all changes')
  await v.page.waitForTimeout(1200)
  const after = await pages(v)
  expect(after.length).toBeLessThan(before.length)
  const w = await open((await v.save()).bytes)
  expect(after).toEqual(await pages(w))
  await v.page.locator('button[aria-label^="Undo"]').first().click()
  await v.page.waitForTimeout(1200)
  expect(await pages(v)).toEqual(before)
  expect(v.errors).toEqual([])
}, 90_000)

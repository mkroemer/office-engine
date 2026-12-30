/** A document that says how it may be changed is followed: read-only, comments, tracked changes; a signature (#296) */
import { expect, test } from 'bun:test'
import { bareDocx, para, table, wordPart, type DocxParts } from '../test/docx-builder'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { useBrowser, viewer } from './harness'

useBrowser()

const src = async (settings: string, body = '', files: DocxParts['files'] = {}) => {
  const docx = await bareDocx(para('The agreed text') + body, {
    files: { 'word/settings.xml': wordPart('settings', settings), ...files },
    rels: '<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
    types: '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>',
  })
  return `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await docx.arrayBuffer()).toString('base64')}`
}
const protect = (edit: string, more = '') => `<w:documentProtection w:edit="${edit}" w:enforcement="1" ${more}/>`
const open = async (settings: string, props: Record<string, unknown> = {}, ...more: [body?: string, files?: DocxParts['files']]) => {
  const v = await viewer({ src: await src(settings, ...more), name: 'case.docx', editable: true, onSave: true, ...props })
  await v.page.locator('.de-page .de-p').first().waitFor()
  return v
}
const text = async (v: Awaited<ReturnType<typeof viewer>>) => (await v.page.locator('.de-page .de-p').first().innerText()).trim()
const xmlOf = async (v: Awaited<ReturnType<typeof viewer>>) => (await ZipArchive.open(new BlobSource(new Blob([new Uint8Array((await v.save()).bytes)])))).text('word/document.xml')

test('one that asks for tracking opens with it on; it can be turned off (#296)', async () => {
  const v = await open('<w:trackRevisions/>')
  await v.selectText('agreed', 'end')
  await v.page.keyboard.type(' new')
  await v.page.waitForFunction(() => document.querySelector('.de-page')?.textContent?.includes('agreed new'))
  expect(await xmlOf(v)).toMatch(/<w:ins [^>]*>.*new.*<\/w:ins>/)
  await v.btn('Track changes').click()
  await v.selectText('text', 'end')
  await v.page.keyboard.type(' plain')
  await v.page.waitForFunction(() => document.querySelector('.de-page')?.textContent?.includes('text plain'))
  expect(await xmlOf(v)).not.toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>).)*plain/)
})

test('one that takes tracked changes only: tracking stays on (#296)', async () => {
  const v = await open(protect('trackedChanges'))
  await v.page.getByText('every change to be tracked').waitFor()
  expect(await v.btn('Track changes').isDisabled()).toBe(true)
  await v.selectText('agreed', 'end')
  await v.page.keyboard.type(' new')
  await v.page.waitForFunction(() => document.querySelector('.de-page')?.textContent?.includes('agreed new'))
  expect(await xmlOf(v)).toMatch(/<w:ins [^>]*>.*new.*<\/w:ins>/)
})

test('a read-only one is not edited, and says why; without a password it can be all the same (#296)', async () => {
  const v = await open(protect('readOnly'))
  await v.page.getByText('it can only be read').waitFor()
  expect(await v.page.locator('.de-page [contenteditable], .de-pages[contenteditable]').count()).toBe(0)
  await v.selectText('agreed')
  await v.page.keyboard.type('X')
  expect(await text(v)).toBe('The agreed text')
  await v.page.getByRole('button', { name: 'Edit anyway' }).click()
  await v.page.locator('.de-pages[contenteditable]').waitFor()
  await v.selectText('agreed')
  await v.page.keyboard.type('new')
  await v.page.waitForFunction(() => document.querySelector('.de-page')?.textContent?.includes('The new text'))
  expect(v.errors).toEqual([])
})

test('with a password there is no way around; comments are made where they are what is allowed (#296)', async () => {
  const v = await open(protect('comments', 'w:hash="abc=" w:salt="x"'))
  await v.page.getByText('only comments can be added').waitFor()
  expect(await v.page.getByRole('button', { name: 'Edit anyway' }).count()).toBe(0)
  expect(await v.page.locator('.de-pages[contenteditable]').count()).toBe(0)
  await v.selectText('agreed')
  await v.page.keyboard.press('ControlOrMeta+Alt+KeyM')
  await v.page.locator('.de-cm-draft textarea').fill('Is it?')
  await v.page.keyboard.press('Enter')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page [data-cm]').length > 0)
  expect(await xmlOf(v)).toContain('commentRangeStart')
})

test('a host that opens it for reading keeps it so: comments are written once the reader asks for that (#296)', async () => {
  const v = await open(protect('comments'), { editable: false })
  await v.page.getByText('only comments can be added').waitFor()
  await v.selectText('agreed')
  await v.page.keyboard.press('ControlOrMeta+Alt+KeyM')
  await v.page.waitForTimeout(300)
  expect(await v.page.locator('.de-cm-draft').count()).toBe(0)
  expect(await v.page.getByRole('button', { name: 'Save' }).count()).toBe(0)
  await v.page.getByRole('button', { name: 'Comment', exact: true }).click()
  expect(await v.page.locator('.de-pages[contenteditable]').count()).toBe(0)
  await v.selectText('agreed')
  await v.page.keyboard.press('ControlOrMeta+Alt+KeyM')
  await v.page.locator('.de-cm-draft textarea').fill('Is it?')
  await v.page.keyboard.press('Enter')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page [data-cm]').length > 0)
  expect(await xmlOf(v)).toContain('commentRangeStart')
  // (and back to reading)
  await v.page.getByRole('button', { name: 'View', exact: true }).click()
  await v.selectText('text')
  await v.page.keyboard.press('ControlOrMeta+Alt+KeyM')
  await v.page.waitForTimeout(300)
  expect(await v.page.locator('.de-cm-draft').count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('without the toolbar there is no button that edits, in the line neither (#296)', async () => {
  for (const edit of ['readOnly', 'comments', 'forms']) {
    const v = await open(protect(edit), { editable: false, toolbar: false })
    await v.page.locator('.de-protected').waitFor()
    expect([edit, await v.page.locator('.de-protected button').count()]).toEqual([edit, 0])
    await v.page.close()
  }
})

test('tracked changes only: what cannot be tracked is off, in the toolbar, the menu, by key, mouse and paste (#296)', async () => {
  const v = await open(protect('trackedChanges'), {}, table([['a', 'b'], ['c', 'd']]) + para('after'))
  const was = await xmlOf(v)
  for (const name of ['Page setup', 'Header & footer', 'Bulleted list', 'Center']) expect([name, await v.btn(name).isDisabled()]).toEqual([name, true])
  await v.selectText('c')
  expect(await v.page.getByRole('button', { name: 'Merge cells' }).count()).toBe(0)
  await v.page.locator('.de-page td', { hasText: 'c' }).click({ button: 'right' })
  for (const name of ['Delete row', 'Delete column', 'Insert row below', 'Distribute columns evenly']) expect([name, await v.page.getByRole('menuitem', { name }).isDisabled()]).toEqual([name, name.startsWith('Distribute')])
  await v.page.keyboard.press('Escape')
  expect(await v.page.locator('.de-col-resize, .de-hf-zone').count()).toBe(0)
  await v.selectText('agreed')
  await v.page.keyboard.press('ControlOrMeta+b')
  await v.page.getByText('this change cannot be tracked').waitFor()
  for (const key of ['e', 'r', 'j', '1', '2', '5', 'm', ']', '[', '=', 'Shift+=', 'Shift+l', 'Space', 'Alt+1']) await v.page.keyboard.press(`ControlOrMeta+${key}`)
  expect(await xmlOf(v)).toBe(was)
  await v.selectText('after', 'end')
  await v.page.evaluate(() => {
    const data = new DataTransfer()
    data.setData('text/html', '<h1>Head</h1><table><tr><td>e</td><td>f</td></tr></table><p>tail</p>')
    document.activeElement!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: data, bubbles: true, cancelable: true }))
  })
  await v.page.waitForFunction(() => document.querySelector('.de-page')?.textContent?.includes('tail'))
  const xml = await xmlOf(v)
  expect(xml.split('<w:tbl>').length).toBe(3)
  // (without what was put in, the paragraph marks that came with it too, it is the document there was)
  const texts = (x: string) => x.replace(/<w:ins [^>]*[^/]>[\s\S]*?<\/w:ins>/g, '').match(/<w:t[ >][^<]*/g)
  expect(texts(xml)).toEqual(texts(was))
  expect(v.errors).toEqual([])
})

test('tracked changes only: paragraphs and a table copied, cut or dragged within the document go in (#296)', async () => {
  const v = await open(protect('trackedChanges'), {}, '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>Middle</w:t></w:r></w:p>' + table([['a', 'b'], ['c', 'd']]) + para('after it'))
  await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
  const was = await xmlOf(v)
  await v.selectText('after', 'end')
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.press('ControlOrMeta+c')
  await v.selectText('after it', 'end')
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.waitForFunction(() => document.querySelector('.de-page')!.textContent!.split('Middle').length > 2)
  await v.selectText('agreed')
  await v.page.keyboard.press('ControlOrMeta+x')
  await v.selectText('Middle', 'end')
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.locator('.de-page .de-p', { hasText: 'Middleagreed' }).waitFor()
  await v.selectText('text')
  const [from, to] = [await v.page.evaluate(() => getSelection()!.getRangeAt(0).getBoundingClientRect().toJSON()), (await v.page.locator('.de-page td', { hasText: 'd' }).first().boundingBox())!]
  await v.page.mouse.move(from.x + 5, from.y + from.height / 2)
  await v.page.mouse.down()
  await v.page.waitForTimeout(200)
  await v.page.mouse.move(from.x + 15, from.y + from.height / 2, { steps: 3 })
  await v.page.mouse.move(to.x + 6, to.y + to.height / 2, { steps: 5 })
  await v.page.mouse.up()
  await v.page.locator('.de-page td', { hasText: 'text' }).waitFor()
  const xml = await xmlOf(v)
  expect([xml.split('<w:tbl>').length, xml.split('<w:jc w:val="center"/>').length]).toEqual([3, 2])
  const texts = (x: string) => x.replace(/<w:ins [^>]*[^/]>[\s\S]*?<\/w:ins>/g, '').replace(/w:delText/g, 'w:t').match(/<w:t[ >][^<]*/g)!.map((t) => t.replace(/^[^>]*>/, '')).join('')
  expect(texts(xml)).toBe(texts(was))
  expect(v.errors).toEqual([])
})

test('tracked changes only: rows and columns are put in and deleted as changes, a column under a merged cell is not (#296)', async () => {
  const wide = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>wide</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>left</w:t></w:r></w:p></w:tc><w:tc><w:tcPr/><w:p><w:r><w:t>right</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
  const v = await open(protect('trackedChanges'), {}, table([['a', 'b'], ['c', 'd']]) + para('between') + wide + para('after'))
  const act = async (cell: string, name: string) => {
    await v.selectText(cell)
    await v.page.locator('.de-page td', { hasText: cell }).first().click({ button: 'right' })
    await v.page.getByRole('menuitem', { name }).click()
  }
  const was = await xmlOf(v)
  await act('left', 'Delete column')
  await v.page.getByText('this change cannot be tracked').waitFor()
  expect(await xmlOf(v)).toBe(was)
  await act('left', 'Delete row')
  await act('c', 'Insert row below')
  await act('c', 'Delete column')
  const xml = await xmlOf(v)
  expect(['<w:cellDel ', '<w:cellIns ', '<w:trPr><w:ins ', '<w:trPr><w:del '].map((x) => xml.split(x).length - 1)).toEqual([3, 0, 1, 1])
  expect(v.errors).toEqual([])
})

test('the line about a signature goes with the signature (#296)', async () => {
  const DS = 'http://schemas.openxmlformats.org/package/2006/relationships'
  const rel = (id: string, type: string, to: string) => `<Relationship Id="${id}" Type="${type}" Target="${to}"/>`
  const rels = (...x: string[]) => `<Relationships xmlns="${DS}">${x.join('')}</Relationships>`
  const v = await open('', {}, '', {
    '_rels/.rels': rels(rel('rId1', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument', 'word/document.xml'), rel('rIdSig', `${DS}/digital-signature/origin`, '_xmlsignatures/origin.sigs')),
    '_xmlsignatures/origin.sigs': '',
    '_xmlsignatures/_rels/origin.sigs.rels': rels(rel('rId1', `${DS}/digital-signature/signature`, 'sig1.xml')),
    '_xmlsignatures/sig1.xml': '<Signature xmlns="http://www.w3.org/2000/09/xmldsig#"/>',
  })
  const line = v.page.getByText('This file is digitally signed')
  await line.waitFor()
  await v.save()
  expect(await line.count()).toBe(1)
  await v.selectText('agreed')
  await v.page.keyboard.type('new')
  await v.save()
  await line.waitFor({ state: 'detached' })
})

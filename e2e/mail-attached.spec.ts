/** The File menu of a mail offers the files of attached messages under each (#274); an invitation says when (#276). */
import { expect, test } from 'bun:test'
import { msgFile } from '../test/mail-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

test('an attached Outlook item and its file are saved from the menu, the file under the item’s subject; the meeting is in the header', async () => {
  const SUBJECT = 'Signed contract of the framework agreement for the coming year'
  const msg = msgFile({
    subject: 'Fwd',
    messageClass: 'IPM.Schedule.Meeting.Request',
    appointment: { start: new Date(Date.UTC(2026, 10, 3, 9, 15)), location: 'Room 4' },
    attachments: [{ name: 'Forwarded', message: { subject: SUBJECT, body: 'Inside.', attachments: [{ name: 'contract.pdf', data: new TextEncoder().encode('%PDF') }] } }],
  })
  const v = await viewer({ src: `data:application/vnd.ms-outlook;base64,${Buffer.from(msg).toString('base64')}`, name: 'm.msg' }, { viewport: { width: 900, height: 700 } })
  await v.page.getByText('Inside.').first().waitFor()
  const text = await v.page.locator('.de-page-inner').first().innerText()
  for (const t of ['When', '2026', 'Where', 'Room 4']) expect(text).toContain(t)
  await v.page.locator('.de-dd.de-file').click()
  const pop = v.page.locator('.de-dd-pop')
  await pop.waitFor()
  const menu = await pop.innerText()
  // (headings are drawn in capitals)
  expect(menu.toLowerCase()).toContain('attachments › signed contract of the framework agreem…')
  if (process.env.SHOT) await pop.screenshot({ path: process.env.SHOT })
  expect((await pop.boundingBox())!.width).toBeLessThanOrEqual(420)
  await v.page.keyboard.press('Escape')
  const item = await v.downloadAs('Forwarded.msg')
  expect(item.name).toBe('Forwarded.msg')
  expect(item.bytes.subarray(0, 4).toString('hex')).toBe('d0cf11e0')
  const pdf = await v.downloadAs('contract.pdf')
  expect([pdf.name, pdf.text]).toEqual(['contract.pdf', '%PDF'])
  expect(v.errors).toEqual([])
})

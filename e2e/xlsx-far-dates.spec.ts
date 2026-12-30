import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { useBrowser, viewer } from './harness'

useBrowser()

test('ACCRINT with a date past the year 9999 says #NUM!, and the sheet goes on: the next formula, Undo, Save (#1271)', async () => {
  const blob = await book({ sheets: [{ name: 'Staff', rows: rows([['Name', 'Pay'], ['Ann', 10], ['Bob', 20]]) }] })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'staff.xlsx', editable: true, onSave: true })
  await v.typeCell('D1', '=ACCRINT(DATE(2024,1,1),1E+10,DATE(2024,6,1),0.05,1000,2)')
  await v.waitShown('D1', '#NUM!')
  await v.typeCell('D3', '=1+1')
  await v.waitShown('D3', '2')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.waitShown('D3', '')
  const { bytes } = await v.save()
  const saved = await ZipArchive.open(new BlobSource(new Blob([bytes])))
  expect(await saved.text('xl/worksheets/sheet1.xml')).toContain('<v>#NUM!</v>')
  expect(v.errors).toEqual([])
})

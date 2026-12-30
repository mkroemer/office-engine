import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

test('a grand total leaves out the AGGREGATE totals above it, those of the file and one typed; Undo (#1236)', async () => {
  const blob = await book({ sheets: [{ name: 'Sales', rows: rows([[100], [200], [{ f: '_xlfn.AGGREGATE(9,3,A1:A2)', v: 300 }], [400], [500], [null], [{ f: '_xlfn.AGGREGATE(9,3,A1:A6)', v: 1200 }], [{ f: 'SUBTOTAL(9,A1:A6)', v: 1200 }]]) }] })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'sales.xlsx', editable: true, onSave: true })
  await v.waitShown('A7', '1200')
  await v.typeCell('A1', '150')
  await v.waitShown('A3', '350')
  await v.waitShown('A7', '1250')
  await v.waitShown('A8', '1250')
  await v.typeCell('A6', '=AGGREGATE(9,3,A4:A5)')
  await v.waitShown('A6', '900')
  await v.waitShown('A7', '1250')
  await v.waitShown('A8', '1250')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.waitShown('A3', '300')
  await v.waitShown('A8', '1200')
  expect(v.errors).toEqual([])
})

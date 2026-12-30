/** A CSV in a Windows code page, as Excel saves it, in the browser's own decoders. */
import { expect, test } from 'bun:test'
import { encoderOf } from '../src/core/textfile'
import { useBrowser, viewer } from './harness'

useBrowser()

const open = (encoding: string, csv: string) =>
  viewer({ src: 'gen/notes.csv', name: 'notes.csv' }, { setup: (v) => v.page.route('**/gen/notes.csv', (r) => r.fulfill({ body: Buffer.from(encoderOf(encoding)!(csv)!), contentType: 'application/octet-stream' })) })

test('Italian in Windows-1252 is not read as Vietnamese (#737)', async () => {
  const v = await open('windows-1252', 'note,name\nPuò ciò,Ada\nIniziò a São Paulo,Bruno\n')
  await v.waitShown('A2', 'Può ciò')
  await v.waitShown('A3', 'Iniziò a São Paulo')
  expect(v.errors).toEqual([])
})

test('Vietnamese in Windows-1258 is', async () => {
  const v = await open('windows-1258', 'Họ tên,Lớp\nChị Hạnh,A\nBị cụ,B\n')
  await v.waitShown('A2', 'Chị Hạnh')
  await v.waitShown('A3', 'Bị cụ')
  expect(v.errors).toEqual([])
})

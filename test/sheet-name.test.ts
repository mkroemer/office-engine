/** The name a sheet gets from the file it is read from, opened or imported (#855). */
import { describe, expect, test } from 'bun:test'
import { fileBase, sheetName } from '../src/core/names'
import { Engine } from '../src/core/worker/engine'

const rows = 'a,b\n1,2\n'
const names = (x: any): string[] => x.sheets.map((s: any) => s.name)
async function open(file: Blob, name?: string) {
  const engine = new Engine(() => {})
  const info = await engine.open(file, name === undefined ? {} : { name })
  return { engine, names: names(info.xlsx) }
}

/** [file, its sheet] */
const FILES: [string, string][] = [
  ['Sales 25.12.2026.csv', 'Sales 25.12.2026'],
  ['v1.2.csv', 'v1.2'],
  ['v1.2.csv.gz', 'v1.2'],
  ['cities.TSV', 'cities'],
  ["'Price list'.csv", '_Price list_'],
  ["Anna's list.csv", "Anna's list"],
  ['Report [final]: a?.csv', 'Report _final__ a_'],
  ['A name of more than thirty-one letters.csv', 'A name of more than thirty-one'],
  // (cut before an apostrophe, and in an emoji)
  ["123456789012345678901234567890'x.csv", '123456789012345678901234567890_'],
  ['123456789012345678901234567890😀.csv', '123456789012345678901234567890'],
  ['日本 2026.01.csv', '日本 2026.01'],
]

describe('the sheet of a CSV file', () => {
  test('opened and imported it has the same name, and keeps it when the workbook is saved', async () => {
    for (const [file, want] of FILES) {
      const opened = await open(new File([rows], file, { type: 'text/csv' }))
      expect([file, 'opened', ...opened.names]).toEqual([file, 'opened', want])
      const { engine } = await open(new File([rows], 'x.csv'))
      const res = await engine.call('xlsx.import', [0, new File([rows], file, { type: 'text/csv' }), {}])
      expect([file, 'imported', ...names(res)]).toEqual([file, 'imported', 'x', want])
      expect((await open((await engine.call('save', [])) as Blob, 'x.xlsx')).names).toEqual(['x', want])
      expect((await open((await opened.engine.call('save', [])) as Blob, 'x.xlsx')).names).toEqual([want])
    }
  })

  test('a name given to an import is the name: nothing of it is taken for an extension', async () => {
    const { engine } = await open(new File([rows], 'x.csv'))
    for (const name of ['Sales 25.12.2025', 'Sales 25.12.2026', 'v1.2', 'plan.b']) expect(names(await engine.call('xlsx.import', [0, new File([rows], 'y.csv'), { name }]))[1]).toBe(name)
  })

  test('two files with one name, none, or only an extension', async () => {
    const { engine } = await open(new File([rows], 'x.csv'))
    const add = async (file: Blob, name?: string) => names(await engine.call('xlsx.import', [0, file, name === undefined ? {} : { name }]))[1]
    expect(await add(new File([rows], "'q'.csv"))).toBe('_q_')
    expect(await add(new File([rows], '_q_.csv'))).toBe('_q__2')
    expect(await add(new Blob([rows]))).toBe('Imported')
    expect(await add(new File([rows], '.csv'))).toBe('Imported_2')
    expect(await add(new File([rows], 'y.csv'), '')).toBe('Imported_3')
    expect((await open(new File([rows], '.csv', { type: 'text/csv' }))).names).toEqual(['Sheet1'])
  })

  test('a formula names it: the quotes of a sheet name are its own', async () => {
    const { engine } = await open(new File(['5\n'], "'Price list'.csv"))
    await engine.call('xlsx.load', [0])
    await new Promise((r) => setTimeout(r, 50))
    await engine.call('xlsx.set', [0, [{ r: 2, c: 0, input: "='_Price list_'!A1*2" }]])
    expect(((await engine.call('xlsx.cell', [0, 2, 0])) as any).value).toBe('10')
  })
})

test('a web page saved as .xls: its sheets, named by the page or after the file', async () => {
  const page = (title: string) => new Blob([`<html><body><table${title ? ` data-sheet-name="${title}"` : ''}><tr><td>1</td></tr></table></body></html>`])
  expect((await open(page(''), "'Q3' 25.12.2026.xls")).names).toEqual(["_Q3' 25.12.2026"])
  expect((await open(page('[A]'), 'x.xls')).names).toEqual(['_A_'])
})

test('fileBase, sheetName', () => {
  expect(['a.csv', 'Report 12.2026', 'v1.2', 'a.b.csv', '.gitignore', '', 'a. b', 'x.svgz', 'no'].map((n) => fileBase(n))).toEqual(['a', 'Report 12.2026', 'v1.2', 'a.b', '', '', 'a. b', 'x', 'no'])
  expect(fileBase(undefined)).toBe('')
  expect(["'", "''", " 'a' ", 'a\u0001b', '  ', 'x'.repeat(40)].map(sheetName)).toEqual(['_', '__', '_a_', 'a_b', '', 'x'.repeat(31)])
})

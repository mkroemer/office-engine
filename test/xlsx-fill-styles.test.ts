import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { book, openBook } from './xlsx-builder'

/** the format of a filled cell is that of the source cell it repeats, whether its value is a series or a copy (#714) */
describe('formats of a filled series (#714)', () => {
  const STYLES =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills><borders count="1"><border/></borders>' +
    '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>' +
    '<xf numFmtId="0" fontId="0" fillId="1" borderId="0"/><xf numFmtId="2" fontId="0" fillId="0" borderId="0"/><xf numFmtId="9" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0"/></cellXfs></styleSheet>'
  const n = (ref: string, v: number, s: number) => `<c r="${ref}" s="${s}"><v>${v}</v></c>`
  const t = (ref: string, v: string, s: number) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t>${v}</t></is></c>`

  for (const dir of ['down', 'right'] as const) {
    test(`filled ${dir}`, async () => {
      const lanes = [
        [n('', 1, 1), n('', 2, 0)],
        [n('', 1, 2), n('', 2, 3)],
        [t('', 'Item 1', 4), t('', 'Item 2', 0)],
      ]
      const at = (lane: number, i: number) => (dir === 'down' ? [i, lane] : [lane, i])
      const rows = new Map<number, string>()
      lanes.forEach((cells, lane) =>
        cells.forEach((xml, i) => {
          const [r, c] = at(lane, i)
          rows.set(r, (rows.get(r) ?? '') + xml.replace('r=""', `r="${'ABCDEF'[c]}${r + 1}"`))
        }),
      )
      const { engine } = await openBook(await book({ sheets: [{ name: 'S', rows: [...rows].sort((a, b) => a[0] - b[0]).map(([r, x]) => `<row r="${r + 1}">${x}</row>`).join('') }], styles: STYLES }))
      const range = dir === 'down' ? { r0: 0, c0: 0, r1: 5, c1: 2 } : { r0: 0, c0: 0, r1: 2, c1: 5 }
      const source = dir === 'down' ? { r0: 0, c0: 0, r1: 1, c1: 2 } : { r0: 0, c0: 0, r1: 2, c1: 1 }
      await (engine as Engine).call('xlsx.sheetOp', [0, { op: 'fill', range, dir, mode: 'auto', src: source }])
      const read = async (lane: number) =>
        Promise.all(
          [2, 3, 4, 5].map(async (i) => {
            const [r, c] = at(lane, i)
            const b: any = await (engine as Engine).call('xlsx.block', [0, r, r + 1])
            const cell = b.rows[0].cells.find((x: any) => x[0] === c)
            return [cell[1], cell[2]]
          }),
        )
      expect(await read(0)).toEqual([['3', 1], ['4', 0], ['5', 1], ['6', 0]])
      expect(await read(1)).toEqual([['3.00', 2], ['400%', 3], ['5.00', 2], ['600%', 3]])
      expect(await read(2)).toEqual([['Item 3', 4], ['Item 4', 0], ['Item 5', 4], ['Item 6', 0]])
    })
  }
})

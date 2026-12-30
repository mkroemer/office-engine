import { describe, expect, test } from 'bun:test'
import { strFromU8 } from 'fflate'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { dropSheetInFormula } from '../src/core/xlsx/formula'
import { assertPackageClosed, unzipBlob } from './package-closed'
import { book, openBook, rows } from './xlsx-builder'

const TABS = ['S1', 'S2', 'S 3', 'Sum']

describe('#247 a 3-D reference whose end sheet is deleted goes on over the sheets left of it', () => {
  test('the end becomes the next sheet towards the other one; #REF! when the run had no other sheet', () => {
    const drop = (f: string, name: string) => dropSheetInFormula(f, name, TABS)
    expect(drop("SUM('S1:S 3'!A1)", 'S1')).toBe("SUM('S2:S 3'!A1)")
    expect(drop("SUM('S1:S 3'!A1:B2)", 'S 3')).toBe("SUM('S1:S2'!A1:B2)")
    // (one sheet left of the run: a plain reference)
    expect(drop('SUM(S1:S2!$A$1)', 'S1')).toBe("SUM('S2'!$A$1)")
    expect(drop('SUM(S1:S2!A:A)', 'S2')).toBe("SUM('S1'!A:A)")
    // written from the last sheet to the first
    expect(drop("SUM('S 3:S1'!A1)", 'S1')).toBe("SUM('S 3:S2'!A1)")
    expect(drop('SUM(S1:S1!A1)', 'S1')).toBe('SUM(#REF!)')
    expect(drop('SUM(S1!A1)+SUM(s1:sum!A1)', 'S1')).toBe("SUM(#REF!)+SUM('S2:sum'!A1)")
    // an end the workbook has no tab for, or no order to go by
    expect(drop('SUM(S1:Gone!A1)', 'S1')).toBe('SUM(#REF!)')
    expect(dropSheetInFormula('SUM(S1:S2!A1)', 'S1')).toBe('SUM(#REF!)')
  })

  const RUN = 'S1:S3!A1'
  const workbook = () =>
    book({
      // (with `$`: without it a name is read from the cell that uses it)
      names: '<definedName name="All">S1:S3!$A$1</definedName>',
      sheets: [
        { name: 'S1', rows: rows([[1]]) },
        { name: 'S2', rows: rows([[2]]) },
        { name: 'S3', rows: rows([[4]]) },
        {
          name: 'Sum',
          rows: rows([[{ f: `SUM(${RUN})`, v: 7 }, 'n'], [{ f: 'SUM(All)', v: 7 }, 1]]),
          tail:
            `<conditionalFormatting sqref="C1"><cfRule type="expression" priority="1"><formula>SUM(${RUN})&gt;0</formula></cfRule></conditionalFormatting>` +
            `<dataValidations count="1"><dataValidation type="custom" sqref="D1"><formula1>SUM(${RUN})&gt;0</formula1></dataValidation></dataValidations>` +
            '<tableParts count="1"><tablePart xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></tableParts>',
        },
      ],
      parts: {
        'xl/worksheets/_rels/sheet4.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
        'xl/tables/table1.xml': `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="B1:B2"><tableColumns count="1"><tableColumn id="1" name="n"><calculatedColumnFormula>SUM(${RUN})</calculatedColumnFormula></tableColumn></tableColumns></table>`,
      },
    })

  for (const loaded of [true, false])
    test(`in cells, names, rules and tables, the sheet of the formulas ${loaded ? 'read' : 'not read yet'}`, async () => {
      const src = await workbook()
      const o = await openBook(src, loaded ? 3 : 1)
      await o.engine.call('xlsx.bookOp', [{ op: 'delete', index: 0 }])
      if (loaded) expect([await o.shown(2, 0, 0), await o.shown(2, 1, 0)]).toEqual(['6', '6'])
      const saved = (await o.engine.call('save', [])) as Blob
      await assertPackageClosed(saved, src)
      const z = await unzipBlob(saved)
      const sheet = strFromU8(z['xl/worksheets/sheet4.xml'])
      // (names that read like cells are quoted)
      const left = "'S2:S3'!A1"
      expect(sheet).toContain(`<f>SUM(${left})</f>`)
      expect(sheet).toContain(`<formula>SUM(${left})&gt;0</formula>`)
      expect(sheet).toContain(`<formula1>SUM(${left})&gt;0</formula1>`)
      expect(strFromU8(z['xl/workbook.xml'])).toContain(`<definedName name="All">'S2:S3'!$A$1</definedName>`)
      expect(strFromU8(z['xl/tables/table1.xml'])).toContain(`<calculatedColumnFormula>SUM(${left})</calculatedColumnFormula>`)
      const re = await openBook(saved, 2)
      expect(await re.shown(2, 0, 0)).toBe('6')
      expect(await re.shown(2, 1, 0)).toBe('6')
    }, 60000)

  test('in a room, where sheets are moved at the same moment: every copy takes the order the deletion is applied to', async () => {
    const settle = async (cs: Collab[]) => {
      for (let i = 0; i < 300; i++) {
        await new Promise((r) => setTimeout(r, 10))
        await Promise.all(cs.map((c) => c.session.idle()))
        if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    const src = await workbook()
    // the run is S1 to S3; S3 is moved up to stand next to S1, or not yet, when S1 goes
    for (const [deleter, mover, left] of [[0, 30, "'S2:S3'!A1"], [30, 0, "'S3'!A1"]] as const) {
      const hub = new CollabHub()
      const [a, b] = await Promise.all(
        [deleter, mover].map(async (latency, i) => {
          const client = await DocumentClient.open(src, { worker: false })
          await client.call('xlsx.load', 3)
          return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => latency), room: 'x', user: { name: `u${i}` } }) }
        }),
      )
      await settle([a.collab, b.collab])
      await Promise.all([a.client.call('xlsx.bookOp', { op: 'delete', index: 0 }), b.client.call('xlsx.bookOp', { op: 'move', from: 2, to: 1 })])
      await settle([a.collab, b.collab])
      for (const x of [a, b]) {
        const z = await unzipBlob(await x.client.call('save'))
        expect(strFromU8(z['xl/worksheets/sheet4.xml'])).toContain(`<f>SUM(${left})</f>`)
        x.collab.close()
      }
    }
  }, 60000)
})

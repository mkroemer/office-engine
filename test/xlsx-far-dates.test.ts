/**
 * A date past 31/12/9999 is no date: the financial functions give #NUM! for it, as Excel does (#1271). Those that walk from
 * coupon date to coupon date had no end for one past what a `Date` holds, and with them the worker.
 */
import { describe, expect, test } from 'bun:test'
import { evaluateFormula, FormulaError } from '../src/core/xlsx/formula'
import { book, openBook, rows } from './xlsx-builder'

const ev = (text: string, date1904 = false) => {
  const v = evaluateFormula(text, { provider: { value: () => null, date1904 } as never, sheet: 'S', r: 0, c: 0 })
  return v instanceof FormulaError ? v.code : v
}
const LAST = 2958465
/** each function with a date `x` far away in each place it takes one */
const CALLS: ((x: number | string) => string)[] = [
  (x) => `ACCRINT(${x},45444,45400,0.05,1000,2)`, (x) => `ACCRINT(45292,${x},45444,0.05,1000,2)`, (x) => `ACCRINT(45292,45400,${x},0.05,1000,2)`, (x) => `ACCRINT(45292,45400,${x},0.05,1000,4,1,FALSE)`,
  (x) => `ACCRINTM(45292,${x},0.05,1000)`,
  (x) => `ODDLPRICE(45350,${x},45000,0.05,0.06,100,2)`, (x) => `ODDLPRICE(${x},46000,45000,0.05,0.06,100,2)`, (x) => `ODDLYIELD(45350,${x},45000,0.05,99,100,2)`,
  (x) => `ODDFPRICE(45000,${x},44000,45100,0.05,0.06,100,2)`, (x) => `ODDFPRICE(45000,46926,44000,${x},0.05,0.06,100,2)`, (x) => `ODDFYIELD(45000,${x},44000,45100,0.05,90,100,2)`,
  (x) => `PRICE(45000,${x},0.05,0.06,100,2)`, (x) => `YIELD(45000,${x},0.05,99,100,2)`, (x) => `DURATION(45000,${x},0.05,0.06,2)`, (x) => `MDURATION(45000,${x},0.05,0.06,2)`,
  ...['COUPNUM', 'COUPPCD', 'COUPNCD', 'COUPDAYS', 'COUPDAYBS', 'COUPDAYSNC'].map((f) => (x: number | string) => `${f}(45000,${x},2)`),
  ...['DISC', 'INTRATE', 'RECEIVED', 'PRICEDISC', 'YIELDDISC'].map((f) => (x: number | string) => `${f}(45000,${x},${f === 'RECEIVED' || f === 'PRICEDISC' ? 0.05 : 98},100)`),
  (x) => `PRICEMAT(45000,${x},44900,0.05,0.06)`, (x) => `YIELDMAT(45000,${x},44900,0.05,99)`,
  (x) => `XNPV(0.05,{-100,60,60},{45000,45200,${x}})`, (x) => `XIRR({-100,60,60},{45000,45200,${x}})`,
  (x) => `AMORLINC(2400,${x},45500,300,1,0.15)`, (x) => `AMORDEGRC(2400,45000,${x},300,1,0.15)`,
]

describe('a date past the last one', () => {
  test('the last day itself is one, with a time of day too; in the 1904 system it is 2957003', () => {
    for (const x of [LAST, LAST + 0.75]) expect([x, ev(`ACCRINT(45292,45444,${x},0.05,1000,2,0)`)]).toEqual([x, expect.any(Number)])
    expect(ev(`COUPNUM(45000,${LAST},1)`)).toBe(7977)
    expect(ev('ODDLPRICE(45350,2957003,45000,0.05,0.06,100,2)', true)).toEqual(expect.any(Number))
    expect(ev('ODDLPRICE(45350,2957004,45000,0.05,0.06,100,2)', true)).toBe('#NUM!')
    // (the examples of Excel's own help give what they gave)
    expect(ev('ROUND(ACCRINT(39508,39691,39569,0.1,1000,2,0),6)')).toBe(16.666667)
  })

  test('is #NUM! in each function that takes a date, in each place', () => {
    for (const call of CALLS) for (const x of ['1E+10', '1E+300', '99999999', LAST + 1, '8.64E+15']) expect(`${call(x)} ${ev(call(x))}`).toBe(`${call(x)} #NUM!`)
  })

  test('the errors that came before it stay: a text, a date before 1900', () => {
    expect([ev('ACCRINT("x",45444,45400,0.05,1000,2)'), ev('ACCRINT(-1,45444,45400,0.05,1000,2)'), ev('ACCRINT(#N/A,1E+10,45400,0.05,1000,2)')]).toEqual(['#VALUE!', '#NUM!', '#N/A'])
  })
})

test('ODDFYIELD walks through its coupon dates once, whatever number of yields it tries: the price at what it gives is the price asked', () => {
  const at = performance.now()
  for (const [s, m, i, f, basis] of [[2, LAST, 1, 2958000, 4], [45000, LAST, 44000, 45100, 1], [39763, 44256, 39736, 39873, 0]]) {
    const y = ev(`ODDFYIELD(${s},${m},${i},${f},0.05,80,100,4,${basis})`) as number
    expect(ev(`ROUND(ODDFPRICE(${s},${m},${i},${f},0.05,${y},100,4,${basis}),6)`)).toBe(80)
  }
  // (0.3 s; it was more than 15 s for the first of them alone)
  expect(performance.now() - at).toBeLessThan(8000)
})

test('in a workbook: the cell says #NUM!, what is typed after it is computed, the file is saved', async () => {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1, { f: 'ODDLYIELD(45350,A2,45000,0.05,99,100,2)', v: 0 }], [46000]]) }] }))
  await o.set(0, 'H1', '=ACCRINT(DATE(2024,1,1),1E+10,DATE(2024,6,1),0.05,1000,2)')
  await o.set(0, 'H3', '=1+1')
  await o.set(0, 'A2', '10000000000')
  expect([await o.shown(0, 0, 7), await o.shown(0, 2, 7), await o.shown(0, 0, 1)]).toEqual(['#NUM!', '2', '#NUM!'])
  await o.set(0, 'A2', '46000')
  expect(await o.shown(0, 0, 1)).toMatch(/^0\.0/)
  expect(await (await o.save()).text('xl/worksheets/sheet1.xml')).toContain('<c r="H1" t="e"><f>ACCRINT(DATE(2024,1,1),1E+10,DATE(2024,6,1),0.05,1000,2)</f><v>#NUM!</v></c>')
})

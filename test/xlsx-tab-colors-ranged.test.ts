/** Tab colors of a file that comes by ranges (#196): the opening asks for nothing more, they are read afterwards */
import { afterAll, describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { book, rows } from './xlsx-builder'

const SHEETS = 100

/** a workbook of many sheets too large to be worth fetching for a color; `colored`: with tab colors */
async function many(colored: boolean): Promise<Uint8Array> {
  let seed = 1
  // (cells that do not pack small)
  const random = () => (seed = (seed * 48271) % 2147483647)
  const sheets = Array.from({ length: SHEETS }, (_, i) => ({
    name: `S${i + 1}`,
    head: colored ? '<sheetPr><tabColor rgb="FF7030A0"/></sheetPr>' : '<sheetPr><outlinePr summaryBelow="1"/></sheetPr>',
    rows: rows(Array.from({ length: 1000 }, () => [random(), random(), random()])),
  }))
  return new Uint8Array(await (await book({ sheets })).arrayBuffer())
}

const served: { stop(): void }[] = []
afterAll(() => served.forEach((s) => s.stop()))

/** `bytes` behind a server that takes Range requests, and what was asked of it */
function counting(bytes: Uint8Array) {
  const asked: number[] = []
  const server = Bun.serve({
    port: 0,
    fetch(req) {
      const range = /bytes=(\d+)-(\d*)/.exec(req.headers.get('range') ?? '')
      if (!range) return new Response(bytes.slice())
      const from = Number(range[1])
      const to = Math.min(range[2] ? Number(range[2]) : bytes.length - 1, bytes.length - 1)
      asked.push(to - from + 1)
      return new Response(bytes.slice(from, to + 1), { status: 206, headers: { 'content-range': `bytes ${from}-${to}/${bytes.length}` } })
    },
  })
  served.push(server)
  return { url: `http://localhost:${server.port}/book.xlsx`, size: bytes.length, asked, total: () => asked.reduce((a, b) => a + b, 0) }
}

async function opened(bytes: Uint8Array) {
  const from = counting(bytes)
  const said: any[] = []
  const engine = new Engine((event, data: any) => event === 'xlsx:progress' && said.push(data))
  const info: any = await engine.open(from.url, {})
  return { engine, info, said, ...from }
}

describe('a workbook read by ranges', () => {
  test('opening asks for what a workbook without tab colors asks for; the colors come afterwards, a small piece each', async () => {
    const plain = await opened(await many(false))
    const colored = await opened(await many(true))
    expect(colored.asked.length).toBe(plain.asked.length)
    expect(Math.abs(colored.total() - plain.total())).toBeLessThan(2000)
    // (no sheet's cells: the directory, the workbook's own parts and the sheets' relationships)
    expect(colored.total()).toBeLessThan(colored.size / 4)
    expect(colored.info.xlsx.tabColorsLater).toBe(true)
    expect(colored.info.xlsx.sheets[0].tabColor).toBeUndefined()

    const [requests, before] = [colored.asked.length, colored.total()]
    const paths = colored.info.xlsx.sheets.slice(40, 44).map((s: any) => s.path)
    expect(await colored.engine.call('xlsx.tabColors', [paths])).toEqual(Array(4).fill('#7030a0'))
    expect(colored.asked.length - requests).toBe(4)
    expect(colored.total() - before).toBeLessThan(4 * 4500)
    expect(await plain.engine.call('xlsx.tabColors', [paths])).toEqual(Array(4).fill(null))
  })

  test('a sheet that is loaded says its own color', async () => {
    const { engine, said } = await opened(await many(true))
    await engine.call('xlsx.load', [2])
    while (!said.some((p) => p.done)) await new Promise((r) => setTimeout(r, 5))
    expect(said.find((p) => p.tabColor !== undefined)?.tabColor).toBe('#7030a0')
  })
})

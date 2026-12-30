/** The border lines of a sheet as the PDF and the web page draw them, to compare two books. */
import { renderToStaticMarkup } from 'react-dom/server'
import type { DocumentClient } from '../src/core/worker/client'
import { FontBook } from '../src/core/font/book'
import { workbookPages } from '../src/core/xlsx/draw'
import type { Merge, WorkbookMeta } from '../src/core/xlsx/types'
import { Axis } from '../src/react/xlsx/axis'
import { sheetPrintable } from '../src/react/xlsx/print'
import { en } from '../src/react/strings/en'
import { testFont } from './font-builder'
import type { Opened } from './xlsx-builder'

export interface Shape {
  rows?: number
  cols?: number
  hiddenRows?: number[]
  hiddenCols?: number[]
  merges?: Merge[]
  colStyles?: [number, number, number][]
  gridLines?: boolean
}

interface Stroke {
  /** the middle of the line, and whether it lies flat */
  x: number
  y: number
  flat: boolean
  as: string
}

export interface Drawing {
  pdf: Stroke[]
  /** the borders of each `<td>`, by row and place in it */
  web: Map<string, string>
}

const EM = testFont({ family: 'Calibri', advance: 600, space: 300 })

export async function drawing(o: Opened, { rows = 0, cols = 0, hiddenRows = [], hiddenCols = [], merges = [], colStyles = [], gridLines = true }: Shape): Promise<Drawing> {
  const wb = (o.engine as unknown as { xlsx: Parameters<typeof workbookPages>[0] }).xlsx
  const pdf: Stroke[] = []
  const { pages } = await workbookPages(wb, [0], { fonts: new FontBook([{ family: 'Calibri', src: EM }]), part: async () => null, date: new Date(0), file: 'b.xlsx' })
  pages.forEach((page, p) => {
    /** `m`: where the group stands on the page, so that lines of different blocks are told apart */
    const walk = (items: any[], at: string, m: number[], clip?: { w: number; h: number }) => {
      for (const it of items) {
        if (it.t === 'group') {
          const t: number[] = it.transform ?? [1, 0, 0, 1, 0, 0]
          const box = it.clip && { w: Math.max(...it.clip.map((d: any) => d.x ?? 0)), h: Math.max(...it.clip.map((d: any) => d.y ?? 0)) }
          walk(it.items, at + JSON.stringify(t), [m[0] * t[0], 0, 0, m[3] * t[3], m[4] + m[0] * t[4], m[5] + m[3] * t[5]], box ?? clip)
        } else if (it.t === 'path' && it.stroke && it.d.length === 2) {
          const [a, b] = it.d
          // (what the block's clip hides is not drawn)
          const [cx, cy] = [(a.x + b.x) / 2, (a.y + b.y) / 2]
          if (clip && (cx < -1.5 || cx > clip.w + 1.5 || cy < -1.5 || cy > clip.h + 1.5)) continue
          pdf.push({ x: m[4] + (m[0] * (a.x + b.x)) / 2 + p * 1e5, y: m[5] + (m[3] * (a.y + b.y)) / 2, flat: a.y === b.y, as: `${at} ${JSON.stringify([it.d, it.stroke])}` })
        }
      }
    }
    walk(page.items, `page ${p}`, [1, 0, 0, 1, 0, 0])
  })

  const client = { call: (method: string, ...args: unknown[]) => o.engine.call(method as any, args) } as unknown as DocumentClient
  const rowAxis = new Axis(20)
  const colAxis = new Axis(64)
  for (const r of hiddenRows) rowAxis.set(r, 0)
  for (const c of hiddenCols) colAxis.set(c, 0)
  const meta = (await o.engine.call('xlsx.load' as any, [0])) as WorkbookMeta
  const styles = wb.styles.xfs.map((x) => x.css)
  const out = await sheetPrintable(client, () => 0, { rows, cols, rowAxis, colAxis, merges, colStyles, gridLines, done: true }, { ...meta, sheets: [], styles, formats: wb.styles.xfs.map((x) => x.numFmt), baseFont: {} }, en)
  const web = new Map<string, string>()
  const html = renderToStaticMarkup(out.node as any)
  let r = 0
  for (const tr of html.match(/<tr[\s>].*?<\/tr>/g) ?? []) {
    let c = 0
    for (const td of tr.match(/<td[^>]*>/g) ?? []) {
      for (const [, side, line] of td.matchAll(/(border-(?:top|bottom|left|right)):([^;"]+)/g)) if (line !== 'none') web.set(`row ${r} td ${c} ${side}`, line)
      c++
    }
    r++
  }
  return { pdf, web }
}

/** the lines of `plain` that `other` draws otherwise, or draws something over */
export function lost(plain: Drawing, other: Drawing): string[] {
  const out: string[] = []
  const same = (a: Stroke, b: Stroke) => a.flat === b.flat && Math.abs(a.x - b.x) < 1.5 && Math.abs(a.y - b.y) < 1.5
  const had = new Set(plain.pdf.map((s) => s.as))
  const has = new Set(other.pdf.map((s) => s.as))
  for (const s of plain.pdf) if (!has.has(s.as)) out.push(`pdf lost ${s.as}`)
  for (const s of other.pdf) if (!had.has(s.as) && plain.pdf.some((p) => same(p, s))) out.push(`pdf over ${s.as}`)
  for (const [k, v] of plain.web) if (other.web.get(k) !== v) out.push(`web ${k}: ${v} -> ${other.web.get(k)}`)
  return out
}

/** A file served by ranges from the test itself, which says how each request is answered. */
import type { Viewer } from './harness'

export interface Served {
  bytes: Uint8Array
  /** `drop`: no answer; a number: that status; `whole`: 200 with the whole file */
  mode: 'ok' | 'drop' | 'whole' | number
  /** by where a request starts, where two servers answer by turns */
  etag?: string | ((start: number) => string)
  modified?: string
  /** `mode` holds only for requests that start in [from, size - to): the rest is served, as what a reader has already */
  only?: { from: number; to: number }
  /** range requests answered or refused, the opening probe apart */
  asked: number
}

export async function serve(v: Viewer, served: Served) {
  await v.page.route('**/gen/**', (route) => {
    const range = /bytes=(\d+)-(\d+)/.exec(route.request().headers()['range'] ?? '')
    const probe = range?.[0] === 'bytes=0-0'
    if (!probe) served.asked++
    const at = Number(range?.[1] ?? 0)
    const spared = served.only && (at < served.only.from || at >= served.bytes.length - served.only.to)
    const mode = probe || spared ? 'ok' : served.mode
    if (mode === 'drop') return route.abort('failed')
    if (typeof mode === 'number') return route.fulfill({ status: mode, body: 'no' })
    const etag = typeof served.etag === 'function' ? served.etag(probe ? -1 : at) : served.etag
    const headers = { 'content-type': 'application/pdf', ...(etag ? { etag } : {}), ...(served.modified ? { 'last-modified': served.modified } : {}) }
    if (!range || mode === 'whole') return route.fulfill({ body: Buffer.from(served.bytes), headers })
    const start = Number(range[1])
    const end = Math.min(Number(range[2]) + 1, served.bytes.length)
    return route.fulfill({ status: 206, body: Buffer.from(served.bytes.subarray(start, end)), headers: { ...headers, 'content-range': `bytes ${start}-${end - 1}/${served.bytes.length}` } })
  })
}

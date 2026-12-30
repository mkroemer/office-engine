/** The parts of a PDF file that do not come (#838): the loader that keeps asking for them, and what its source says of them. */
import { afterEach, describe, expect, jest, test } from 'bun:test'
import { HttpRangeSource, SourceError, sourceError, type SourceFault } from '../src/core/source'
import { Ranges } from '../src/react/pdf/ranges'

const tick = (ms = 0) => new Promise((r) => setTimeout(r, ms))
const PAUSES = [5, 5, 5]

/** a read that fails with `fault` while there is one */
function reader(fault: SourceFault | null = null) {
  const r = { fault, asked: 0, read: async (begin: number, end: number) => (r.asked++, r.fault ? Promise.reject(new SourceError(r.fault, r.fault)) : new Uint8Array(end - begin)) }
  return r
}

describe('the parts pdf.js waits for', () => {
  test('a passing fault is tried a few times, then given up and said; what waits goes on once it comes', async () => {
    const r = reader('network')
    const ranges = new Ranges(r.read, PAUSES)
    let got = 0
    void ranges.get(0, 4).then((b) => (got += b.length))
    void ranges.get(0, 4).then((b) => (got += b.length))
    await tick(60)
    expect([r.asked, ranges.fault(), got]).toEqual([4, 'network', 0])
    await tick(30)
    expect(r.asked).toBe(4)
    r.fault = null
    ranges.retry()
    await tick()
    expect([r.asked, ranges.fault(), got]).toEqual([5, null, 8])
  })

  test('one that will not pass by itself is asked once; a page scrolled to asks once more, not at once', async () => {
    for (const fault of ['denied', 'gone', 'changed'] as const) {
      // (with a long time between two, the nudge asks nothing; with none, it asks once)
      for (const [nudgeMs, asked] of [
        [60_000, 1],
        [-1, 2],
      ]) {
        const r = reader(fault)
        const ranges = new Ranges(r.read, PAUSES, nudgeMs)
        void ranges.get(0, 4)
        await tick(20)
        expect([r.asked, ranges.fault()]).toEqual([1, fault])
        ranges.nudge()
        await tick(20)
        expect([r.asked, ranges.fault()]).toEqual([asked, fault])
      }
    }
  })

  test('closed: nothing more is asked, and what waits for the whole file is told', async () => {
    const r = reader('network')
    const ranges = new Ranges(r.read, [20])
    void ranges.get(0, 4)
    const all = ranges.guard(() => new Promise(() => {}))
    await tick()
    ranges.close()
    await expect(all).rejects.toThrow('Document closed')
    await tick(40)
    expect(r.asked).toBe(1)
  })

  test('work that needs the file fails when a part is given up, also one given up before', async () => {
    const r = reader('gone')
    const ranges = new Ranges(r.read, PAUSES)
    void ranges.get(0, 4)
    await tick(10)
    await expect(ranges.guard(() => new Promise(() => {}))).rejects.toMatchObject({ fault: 'gone' })
    expect(r.asked).toBe(2)
    r.fault = null
    expect(await ranges.guard(async () => 'done')).toBe('done')
  })
})

describe('a watched file read by ranges', () => {
  const real = globalThis.fetch
  afterEach(() => {
    globalThis.fetch = real
    jest.useRealTimers()
  })
  const BYTES = new Uint8Array(1000).map((_, i) => i % 251)
  type Answer = (start: number, end: number, signal: AbortSignal) => Response | Promise<Response>
  const DAY = 'Mon, 01 Jan 2024 00:00:00 GMT'
  const LATER = 'Tue, 02 Jan 2024 00:00:00 GMT'
  const part = (start: number, end: number, total = BYTES.length, etag = '"a"', modified = DAY) =>
    new Response(BYTES.subarray(start, end), { status: 206, headers: { 'Content-Range': `bytes ${start}-${end - 1}/${total}`, ETag: etag, 'Last-Modified': modified } })
  async function opened(answer: Answer) {
    globalThis.fetch = (async (_: unknown, init: RequestInit) => {
      const [, a, b] = /bytes=(\d+)-(\d+)/.exec((init.headers as Record<string, string>).Range)!
      return +b === 0 ? part(0, 1) : answer(+a, +b + 1, init.signal as AbortSignal)
    }) as typeof fetch
    const source = (await HttpRangeSource.open('http://x.test/a.pdf', { blockSize: 100 })) as HttpRangeSource
    source.watch()
    return source
  }

  const cases: [string, Answer, SourceFault][] = [
    ['no answer', () => Promise.reject(new TypeError('Failed to fetch')), 'network'],
    ['401', () => new Response('', { status: 401 }), 'denied'],
    ['403', () => new Response('', { status: 403 }), 'denied'],
    ['404', () => new Response('', { status: 404 }), 'gone'],
    ['410', () => new Response('', { status: 410 }), 'gone'],
    ['416', () => new Response('', { status: 416 }), 'changed'],
    ['500', () => new Response('', { status: 500 }), 'server'],
    ['another length', (a, b) => part(a, b, 999), 'changed'],
    ['another ETag and date', (a, b) => part(a, b, 1000, '"b"', LATER), 'changed'],
    ['a sign-in page', () => new Response('<html>sign in</html>', { headers: { 'Content-Type': 'text/html; charset=utf-8' } }), 'denied'],
    ['another file whole', () => new Response(BYTES.subarray(1)), 'changed'],
  ]
  for (const [name, answer, fault] of cases)
    test(`${name}: ${fault}, and the next read asks again`, async () => {
      let ok = false
      const source = await opened((a, b, s) => (ok ? part(a, b) : answer(a, b, s)))
      const e = (await source.read(100, 100).catch((e) => e)) as SourceError
      expect(e.fault).toBe(fault)
      // (as it crosses from the worker)
      expect(sourceError(e.code, e.message)?.fault).toBe(fault)
      ok = true
      expect(await source.read(100, 100)).toEqual(BYTES.slice(100, 200))
    })

  test('the same file whole is read; so is one with another ETag alone (two servers), another date alone, a weak ETag', async () => {
    for (const answer of [
      () => new Response(BYTES),
      (a: number, b: number) => part(a, b, 1000, '"b"'),
      (a: number, b: number) => part(a, b, 1000, '"a"', LATER),
      (a: number, b: number) => part(a, b, 1000, 'W/"b"', LATER),
    ])
      expect(await (await opened(answer)).read(100, 100)).toEqual(BYTES.slice(100, 200))
  })

  test('a request held back behind others is not a silent one: given up only once nothing of the file comes', async () => {
    let trickle!: ReadableStreamDefaultController<Uint8Array>
    let answer!: (r: Response) => void
    const source = await opened((a, b, signal) =>
      a === 100
        ? new Response(new ReadableStream<Uint8Array>({ start: (c) => (trickle = c, signal.addEventListener('abort', () => c.error(new Error('aborted')))) }), { status: 206, headers: { 'Content-Range': `bytes ${a}-${b - 1}/1000` } })
        : new Promise((resolve, reject) => ((answer = resolve), signal.addEventListener('abort', () => reject(new Error('aborted'))))),
    )
    jest.useFakeTimers()
    const flush = async () => {
      for (let i = 0; i < 20; i++) await Promise.resolve()
    }
    const slow = source.read(100, 100)
    const queued = source.read(300, 100)
    await flush()
    // one byte every 20 s: 100 s, and neither is given up
    for (let i = 0; i < 5; i++) {
      jest.advanceTimersByTime(20_000)
      trickle.enqueue(BYTES.subarray(100 + i, 101 + i))
      await flush()
    }
    trickle.enqueue(BYTES.subarray(105, 200))
    trickle.close()
    answer(part(300, 400))
    expect(await slow).toEqual(BYTES.slice(100, 200))
    expect(await queued).toEqual(BYTES.slice(300, 400))
  })

  test('a request that goes silent is given up', async () => {
    const source = await opened((_a, _b, signal) => new Promise((_, reject) => signal.addEventListener('abort', () => reject(new Error('aborted')))))
    jest.useFakeTimers()
    const read = source.read(100, 100).catch((e) => e as SourceError)
    jest.advanceTimersByTime(30_001)
    expect(((await read) as SourceError).fault).toBe('network')
  })
})

/**
 * Gzip files unpacked. The runtime's `DecompressionStream` does the work, but it reads one member and fails on what
 * follows, and a file may hold several, one after the other (RFC 1952, 2.2): `cat a.gz b.gz`, a log that is appended to,
 * every file of `bgzip`. Nothing in the file says where a member ends, so its deflate data is walked through to its last
 * block, without unpacking it.
 */
import { LimitError, readable } from './limits'

/** gzip's magic bytes */
export const isGzip = (b: Uint8Array) => b[0] === 0x1f && b[1] === 0x8b

const DAMAGED = 'The file is damaged: it is a gzip file that does not unpack (an incomplete download or copy?)'

/** `bytes` unpacked. Past `limit` unpacked bytes, all members together, it fails. */
export async function gunzip(bytes: Uint8Array, limit = Infinity, type = ''): Promise<Blob> {
  // (what looks like a second member may be data of the only one: its end is then found to be that of the file)
  let parts = another(bytes) ? members(bytes) : [[0, bytes.length] as Member]
  for (;;) {
    try {
      return await unpack(bytes, parts, limit, type)
    } catch (e) {
      if (e instanceof TooLarge) throw e
      // (no room for it is no damage)
      const err = readable(e)
      if (err instanceof LimitError) throw err
      // zeros after the only member, as a tape or a disk block is filled up with
      const found = members(bytes)
      if (parts.length > 1 || found.length > 1 || found[0][1] >= parts[0][1]) throw new Error(DAMAGED)
      parts = found
    }
  }
}

class TooLarge extends Error {}

/** the bytes of a member: from, to */
type Member = [number, number]

/** whether something in the file, after a member as short as there can be, looks like the start of another */
function another(b: Uint8Array): boolean {
  for (let i = b.indexOf(0x1f, 18); i >= 0; i = b.indexOf(0x1f, i + 1)) if (b[i + 1] === 0x8b && b[i + 2] === 8) return true
  return false
}

/** (not a Blob's stream: one for each of the thousands of members `bgzip` writes takes long in a browser) */
function streamOf(b: Uint8Array): ReadableStream<Uint8Array> {
  let at = 0
  return new ReadableStream({
    pull(ctrl) {
      if (at < b.length) ctrl.enqueue(b.subarray(at, (at += 1 << 16)))
      else ctrl.close()
    },
  })
}

async function unpack(bytes: Uint8Array, parts: Member[], limit: number, type: string): Promise<Blob> {
  // (what is unpacked goes into a Blob by and by, which the browser may keep on the disk)
  const done: Blob[] = []
  let chunks: Uint8Array[] = []
  let held = 0
  let total = 0
  const keep = () => {
    done.push(new Blob(chunks as BlobPart[]))
    chunks = []
    held = 0
  }
  for (const [from, to] of parts) {
    const reader = streamOf(bytes.subarray(from, to)).pipeThrough(new DecompressionStream('gzip') as unknown as TransformStream<Uint8Array, Uint8Array>).getReader()
    for (;;) {
      const { done: end, value } = await reader.read()
      if (end) break
      total += value.length
      if (total > limit) {
        void reader.cancel().catch(() => {})
        throw new TooLarge(`The file is too large to open (over ${Math.round(limit / (1024 * 1024))} MB unpacked)`)
      }
      chunks.push(value)
      if ((held += value.length) > 1 << 24) keep()
    }
  }
  keep()
  return new Blob(done, { type })
}

/** the members of a gzip file; what is not one, and not zeros after the last, makes it damaged */
export function members(b: Uint8Array): Member[] {
  const out: Member[] = []
  for (let at = 0; at < b.length; ) {
    if (!isGzip(b.subarray(at, at + 2))) {
      if (out.length && b.subarray(at).every((x) => !x)) break
      throw new Error(DAMAGED)
    }
    const flags = b[at + 3]
    let i = at + 10
    if (flags & 4) i += 2 + (b[i] | (b[i + 1] << 8))
    // the file's name and a comment, each to a NUL
    for (const f of [8, 16]) if (flags & f) i = b.indexOf(0, i) + 1 || b.length
    if (flags & 2) i += 2
    const end = deflateEnd(b, i)
    // (then its checksum and its length)
    if (end < 0 || end + 8 > b.length) throw new Error(DAMAGED)
    out.push([at, end + 8])
    at = end + 8
  }
  return out
}

/** the order the lengths of the code length code are written in */
const ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15]
/** what a code says: a byte, a length (a distance follows), the end of the block */
const BYTE = 0
const LENGTH = 1
const END = 2

/**
 * A code as a table: for each value of the next bits, how many the code and the extra bits after it take (6 bits), and
 * what it says; 0 where no code is. Null for lengths that make no code.
 */
function table(lengths: Uint8Array, extra: (symbol: number) => number, says: (symbol: number) => number): Uint16Array | null {
  let most = 0
  const count = new Uint16Array(16)
  for (const n of lengths) if (n) {
    count[n]++
    if (n > most) most = n
  }
  const next = new Uint32Array(16)
  let code = 0
  for (let n = 1; n <= 15; n++) {
    code = (code + count[n - 1]) << 1
    next[n] = code
    if (code + count[n] > 1 << n) return null
  }
  const size = 1 << most
  const out = new Uint16Array(size)
  for (let s = 0; s < lengths.length; s++) {
    const n = lengths[s]
    if (!n) continue
    // (codes are written from their first bit, the bits of the file are read from the last)
    let c = next[n]++
    let turned = 0
    for (let k = 0; k < n; k++, c >>= 1) turned = (turned << 1) | (c & 1)
    const v = (n + extra(s)) | (says(s) << 6)
    for (let k = turned; k < size; k += 1 << n) out[k] = v
  }
  return out
}

const literals = (lengths: Uint8Array) => table(lengths, (s) => (s < 265 || s === 285 ? 0 : (s - 261) >> 2), (s) => (s < 256 ? BYTE : s === 256 ? END : LENGTH))
const distances = (lengths: Uint8Array) => table(lengths, (s) => (s < 4 ? 0 : (s - 2) >> 1), () => BYTE)

let fixed: [Uint16Array, Uint16Array] | undefined
const fixedCodes = () => (fixed ??= [literals(Uint8Array.from({ length: 288 }, (_, s) => (s < 144 ? 8 : s < 256 ? 9 : s < 280 ? 7 : 8)))!, distances(new Uint8Array(30).fill(5))!])

/** where the deflate data at `at` ends: the byte after its last one, -1 when the file ends first or it is no such data */
export function deflateEnd(b: Uint8Array, at: number): number {
  let bits = 0
  let have = 0
  const more = () => {
    for (; have <= 24; have += 8) bits |= b[at++] << have
  }
  const skip = (n: number) => {
    if (n > have) {
      n -= have
      at += n >> 3
      n &= 7
      bits = have = 0
      more()
    }
    bits >>>= n
    have -= n
  }
  const take = (n: number) => {
    more()
    const v = bits & ((1 << n) - 1)
    skip(n)
    return v
  }
  for (let last = 0; !last; ) {
    last = take(1)
    const kind = take(2)
    if (kind === 3) return -1
    if (kind === 0) {
      // stored: from the next whole byte its length, the same inverted, the bytes
      at -= have >> 3
      bits = have = 0
      const n = b[at] | (b[at + 1] << 8)
      if (at + 4 > b.length || (n ^ 0xffff) !== (b[at + 2] | (b[at + 3] << 8))) return -1
      at += 4 + n
      if (at > b.length) return -1
      continue
    }
    let codes: (Uint16Array | null)[]
    if (kind === 1) codes = fixedCodes()
    else {
      const [lits, dists, n] = [take(5) + 257, take(5) + 1, take(4) + 4]
      const lengths = new Uint8Array(19)
      for (let k = 0; k < n; k++) lengths[ORDER[k]] = take(3)
      const code = table(lengths, () => 0, (s) => s)
      if (!code) return -1
      const all = new Uint8Array(lits + dists)
      for (let k = 0; k < all.length; ) {
        more()
        const v = code[bits & (code.length - 1)]
        if (!v || at > b.length + 4) return -1
        skip(v & 63)
        const s = v >> 6
        if (s < 16) {
          all[k++] = s
          continue
        }
        const [value, times] = s === 16 ? [all[k - 1], 3 + take(2)] : [0, s === 17 ? 3 + take(3) : 11 + take(7)]
        if (k + times > all.length || (s === 16 && !k)) return -1
        all.fill(value, k, (k += times))
      }
      codes = [literals(all.subarray(0, lits)), distances(all.subarray(lits))]
    }
    const [lit, dist] = codes
    if (!lit || !dist) return -1
    const [inLit, inDist] = [lit.length - 1, dist.length - 1]
    for (;;) {
      more()
      const v = lit[bits & inLit]
      if (!v || at > b.length + 4) return -1
      skip(v & 63)
      const says = v >> 6
      if (says === BYTE) continue
      if (says === END) break
      more()
      const d = dist[bits & inDist]
      if (!d) return -1
      skip(d & 63)
    }
  }
  at -= have >> 3
  return at > b.length ? -1 : at
}

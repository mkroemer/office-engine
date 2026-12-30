/** Writes a compound file (MS-CFB version 3, 512-byte sectors): an embedded object's storage as a file of its own. */

const SECTOR = 512
const MINI = 64
const CUTOFF = 4096
const END = 0xfffffffe
const FREE = 0xffffffff
const FATSECT = 0xfffffffd
const DIFSECT = 0xfffffffc
const NONE = 0xffffffff

export interface CfbStorage {
  /** 32 hex digits, as `Cfb.list` gives it */
  clsid?: string
  kids: Map<string, CfbNode>
}
export type CfbNode = CfbStorage | { data: Uint8Array }

interface Entry {
  name: string
  node: CfbNode
  start: number
  left: number
  right: number
  child: number
}

/** the order of a storage's names: shorter first, then by upper-cased code units */
const order = (a: string, b: string) => a.length - b.length || (a.toUpperCase() < b.toUpperCase() ? -1 : a.toUpperCase() > b.toUpperCase() ? 1 : 0)

const sectors = (bytes: number) => Math.ceil(bytes / SECTOR)

/** the sectors of each kind a file takes: of `entries` directory entries (the root's too) and streams of these lengths */
function plan(entries: number, lengths: number[]) {
  let miniCount = 0
  let used = 0
  for (const n of lengths) {
    if (n >= CUTOFF) used += sectors(n)
    else miniCount += Math.ceil(n / MINI)
  }
  const dirSectors = sectors(entries * 128)
  const miniFatSectors = sectors(miniCount * 4)
  const miniSectors = sectors(miniCount * MINI)
  used += dirSectors + miniFatSectors + miniSectors
  // the FAT counts its own sectors and those of the list of them past the header's 109
  let fatSectors = 1
  let difSectors = 0
  for (;;) {
    difSectors = Math.ceil(Math.max(0, fatSectors - 109) / 127)
    const need = Math.ceil((used + fatSectors + difSectors) / (SECTOR / 4))
    if (need <= fatSectors) break
    fatSectors = need
  }
  return { miniCount, dirSectors, miniFatSectors, miniSectors, fatSectors, difSectors, total: used + fatSectors + difSectors }
}

/** the length of what `writeCfb` writes (the header is a sector of its own) */
export const cfbSize = (entries: number, lengths: number[]) => (plan(entries, lengths).total + 1) * SECTOR

export function writeCfb(root: CfbStorage): Uint8Array {
  // directory order: breadth first; each storage's entries as a balanced tree
  const all: Entry[] = [{ name: 'Root Entry', node: root, start: END, left: NONE, right: NONE, child: NONE }]
  for (let at = 0; at < all.length; at++) {
    const e = all[at]
    if (!('kids' in e.node)) continue
    const first = all.length
    for (const [name, node] of [...e.node.kids].sort((a, b) => order(a[0], b[0]))) all.push({ name: name.slice(0, 31), node, start: 0, left: NONE, right: NONE, child: NONE })
    const tree = (lo: number, hi: number): number => {
      if (lo >= hi) return NONE
      const mid = (lo + hi) >> 1
      all[mid].left = tree(lo, mid)
      all[mid].right = tree(mid + 1, hi)
      return mid
    }
    e.child = tree(first, all.length)
  }

  // streams under the cutoff stand in the mini stream, the others in sectors of their own
  const small: Entry[] = []
  const big: Entry[] = []
  for (const e of all) if ('data' in e.node) (e.node.data.length >= CUTOFF ? big : e.node.data.length ? small : []).push(e)
  const { miniCount, dirSectors, miniFatSectors, miniSectors, fatSectors, difSectors, total } = plan(
    all.length,
    [...big, ...small].map((e) => (e.node as { data: Uint8Array }).data.length),
  )
  const out = new Uint8Array((total + 1) * SECTOR)
  const v = new DataView(out.buffer)
  const fat = new Uint32Array(fatSectors * (SECTOR / 4)).fill(FREE)
  let next = 0
  const chain = (count: number): number => {
    if (!count) return END
    const first = next
    for (let k = 0; k < count; k++) fat[first + k] = k === count - 1 ? END : first + k + 1
    next += count
    return first
  }
  const put = (sector: number, data: Uint8Array) => out.set(data, (sector + 1) * SECTOR)

  for (const e of big) {
    const { data } = e.node as { data: Uint8Array }
    e.start = chain(sectors(data.length))
    put(e.start, data)
  }
  const miniStart = chain(miniSectors)
  const miniFat = new Uint8Array(miniFatSectors * SECTOR).fill(0xff)
  const mv = new DataView(miniFat.buffer)
  let mini = 0
  for (const e of small) {
    const { data } = e.node as { data: Uint8Array }
    const count = Math.ceil(data.length / MINI)
    e.start = mini
    out.set(data, (miniStart + 1) * SECTOR + mini * MINI)
    for (let k = 0; k < count; k++) mv.setUint32((mini + k) * 4, k === count - 1 ? END : mini + k + 1, true)
    mini += count
  }
  const miniFatStart = chain(miniFatSectors)
  if (miniFatSectors) put(miniFatStart, miniFat)
  const dirStart = chain(dirSectors)
  all.forEach((e, id) => {
    const at = (dirStart + 1) * SECTOR + id * 128
    for (let k = 0; k < e.name.length; k++) v.setUint16(at + k * 2, e.name.charCodeAt(k), true)
    v.setUint16(at + 0x40, (e.name.length + 1) * 2, true)
    const storage = 'kids' in e.node
    out[at + 0x42] = id === 0 ? 5 : storage ? 1 : 2
    out[at + 0x43] = 1
    v.setUint32(at + 0x44, e.left, true)
    v.setUint32(at + 0x48, e.right, true)
    v.setUint32(at + 0x4c, e.child, true)
    const clsid = storage ? (e.node as CfbStorage).clsid : undefined
    if (clsid) for (let k = 0; k < 16; k++) out[at + 0x50 + k] = parseInt(clsid.slice(k * 2, k * 2 + 2), 16) || 0
    v.setUint32(at + 0x74, id === 0 ? miniStart : storage ? 0 : e.start, true)
    v.setUint32(at + 0x78, id === 0 ? miniCount * MINI : storage ? 0 : (e.node as { data: Uint8Array }).data.length, true)
  })
  // (an unused entry of a directory sector points nowhere)
  for (let id = all.length; id < dirSectors * 4; id++) for (const o of [0x44, 0x48, 0x4c]) v.setUint32((dirStart + 1) * SECTOR + id * 128 + o, NONE, true)

  const difStart = next
  next += difSectors
  for (let k = 0; k < difSectors; k++) fat[difStart + k] = DIFSECT
  const fatStart = next
  for (let k = 0; k < fatSectors; k++) fat[fatStart + k] = FATSECT
  for (let k = 0; k < fat.length; k++) v.setUint32((fatStart + 1) * SECTOR + k * 4, fat[k], true)
  for (let k = 0; k < difSectors; k++) {
    const at = (difStart + k + 1) * SECTOR
    for (let i = 0; i < 127; i++) {
      const s = 109 + k * 127 + i
      v.setUint32(at + i * 4, s < fatSectors ? fatStart + s : FREE, true)
    }
    v.setUint32(at + 127 * 4, k === difSectors - 1 ? END : difStart + k + 1, true)
  }

  out.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])
  v.setUint16(0x18, 0x3e, true)
  v.setUint16(0x1a, 3, true)
  v.setUint16(0x1c, 0xfffe, true)
  v.setUint16(0x1e, 9, true)
  v.setUint16(0x20, 6, true)
  v.setUint32(0x2c, fatSectors, true)
  v.setUint32(0x30, dirStart, true)
  v.setUint32(0x38, CUTOFF, true)
  v.setUint32(0x3c, miniFatSectors ? miniFatStart : END, true)
  v.setUint32(0x40, miniFatSectors, true)
  v.setUint32(0x44, difSectors ? difStart : END, true)
  v.setUint32(0x48, difSectors, true)
  for (let k = 0; k < 109; k++) v.setUint32(0x4c + k * 4, k < fatSectors ? fatStart + k : FREE, true)
  return out
}

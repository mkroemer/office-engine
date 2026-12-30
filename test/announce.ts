/** `file` (a ZIP) whose directory announces `size` unpacked bytes for the part `name`, whatever the part holds. */
export async function announce(file: Blob, name: string, size: number): Promise<Blob> {
  const zip = new Uint8Array(await file.arrayBuffer())
  const dv = new DataView(zip.buffer)
  const eocd = zip.length - 22
  const directory = zip.slice(dv.getUint32(eocd + 16, true), eocd)
  const cdv = new DataView(directory.buffer)
  const out: Uint8Array[] = []
  for (let p = 0; p < directory.length; ) {
    const names = p + 46
    const nameLen = cdv.getUint16(p + 28, true)
    const end = names + nameLen + cdv.getUint16(p + 30, true) + cdv.getUint16(p + 32, true)
    if (new TextDecoder().decode(directory.subarray(names, names + nameLen)) === name) {
      // (in the ZIP64 field: the size may be past 4 GB)
      const entry = new Uint8Array(46 + nameLen + 12)
      entry.set(directory.subarray(p, names + nameLen))
      const ev = new DataView(entry.buffer)
      ev.setUint32(24, 0xffffffff, true)
      ev.setUint16(30, 12, true)
      ev.setUint16(32, 0, true)
      ev.setUint16(46 + nameLen, 1, true)
      ev.setUint16(48 + nameLen, 8, true)
      ev.setBigUint64(50 + nameLen, BigInt(size), true)
      out.push(entry)
    } else out.push(directory.subarray(p, end))
    p = end
  }
  const tail = zip.slice(eocd)
  new DataView(tail.buffer).setUint32(12, out.reduce((n, e) => n + e.length, 0), true)
  return new Blob([zip.subarray(0, dv.getUint32(eocd + 16, true)), ...out, tail] as BlobPart[])
}

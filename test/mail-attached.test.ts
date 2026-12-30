/** Attached messages and the files attached to them can be saved (#274). */
import { describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { Cfb } from '../src/core/legacy/cfb'
import { cfbSize, writeCfb } from '../src/core/legacy/cfb-write'
import { openMail, readMsg } from '../src/core/mail'
import { Engine } from '../src/core/worker/engine'
import { compressRtf, latin1, msgFile, png, utf8, type MsgSpec } from './mail-builder'

async function open(bytes: Uint8Array, name: string) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info: any = await engine.open(new Blob([bytes as Uint8Array<ArrayBuffer>]), { name })
  await engine.call('docx.start', [])
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  const save = async (k: number) => new Uint8Array(await ((await engine.call('mail.attachment', [k])) as Blob).arrayBuffer())
  return { engine, info, blocks, save, listed: info.mail.attachments as { name: string; type: string; size?: number; in?: { message: number; path: string[] } }[] }
}

const textOf = (b: Block): string =>
  b.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('') : b.t === 'tbl' ? b.rows.map((r) => r.cells.map((c) => c.blocks.map(textOf).join('/')).join(' | ')).join('\n') : ''
const allText = (blocks: Block[]) => blocks.map(textOf).join('\n')

const pdf = latin1('%PDF')
const forwarded = (spec: MsgSpec): MsgSpec => ({ subject: 'Outer', attachments: [{ name: 'Forwarded', message: spec }] })
const inner: MsgSpec = {
  subject: 'Contract',
  fromName: 'Ann',
  fromSmtp: 'ann@x.org',
  body: 'Signed copy inside.',
  recipients: [{ name: 'Bob', smtp: 'bob@y.org' }],
  attachments: [
    { name: 'contract.pdf', mime: 'application/pdf', data: pdf },
    // (a stream past the mini stream's size, and a picture the body shows)
    { name: 'scan.bin', data: new Uint8Array(10_000).fill(7) },
    { name: 'logo.png', mime: 'image/png', cid: 'logo', hidden: true, data: png(4, 4) },
  ],
}

/** `Inner.eml` with contract.pdf, attached to a message, as `depth` messages in one another */
function nested(depth: number, attachments = 1): string {
  let message = ['Subject: level 0', 'Content-Type: multipart/mixed; boundary=b0', '', '--b0', '', 'x']
  for (let k = 0; k < attachments; k++) message.push('--b0', 'Content-Type: application/pdf', 'Content-Disposition: attachment; filename="contract.pdf"', '', '%PDF')
  message.push('--b0--')
  for (let d = 1; d <= depth; d++) {
    message = [`Subject: level ${d}`, `Content-Type: multipart/mixed; boundary=b${d}`, '', `--b${d}`, 'Content-Type: message/rfc822', 'Content-Disposition: attachment; filename="Inner.eml"', '', ...message, `--b${d}--`]
  }
  return message.join('\r\n')
}

describe('mail: attached messages', () => {
  test('.msg: the attached message is offered as a .msg of its own that holds all it held; its files are offered under it', async () => {
    const { listed, save, blocks } = await open(msgFile(forwarded(inner)), 'a.msg')
    expect(listed).toEqual([
      { name: 'Forwarded.msg', type: 'application/vnd.ms-outlook', size: (await save(0)).length },
      { name: 'contract.pdf', type: 'application/pdf', size: 4, in: { message: 0, path: ['Contract'] } },
      { name: 'scan.bin', type: '', size: 10_000, in: { message: 0, path: ['Contract'] } },
    ])
    expect(allText(blocks)).toMatch(/Attachments \| Forwarded\.msg  \d+ KB/)
    expect(await save(1)).toEqual(pdf)

    const file = await save(0)
    const read = readMsg(file)
    const original = readMsg(msgFile(forwarded(inner))).attachments[0].message!
    expect(read).toMatchObject({ subject: 'Contract', from: original.from, to: original.to, body: original.body })
    expect(read.attachments.map((a) => [a.name, a.hidden ?? false, a.cid, a.data])).toEqual(original.attachments.map((a) => [a.name, a.hidden ?? false, a.cid, a.data]))
    // the file's item: the longer property header, the class of an Outlook file, the map of named properties
    const cfb = Cfb.open(file)
    const item = Cfb.open(msgFile(forwarded(inner)))
    const own = item.stream('__attach_version1.0_#00000000/__substg1.0_3701000D/__properties_version1.0')!
    const top = cfb.stream('__properties_version1.0')!
    expect(top.length).toBe(own.length + 8)
    expect([...top.subarray(32)]).toEqual([...own.subarray(24)])
    expect(cfb.stream('__nameid_version1.0/__substg1.0_00030102')).toEqual(item.stream('__nameid_version1.0/__substg1.0_00030102')!)
  })

  test('.msg in .msg in .msg: every file is offered, and the saved message saves its own again', async () => {
    const deep = forwarded(forwarded(inner))
    const { listed, save } = await open(msgFile(deep), 'a.msg')
    expect(listed.map((a) => [a.name, a.in?.path.join(' > ') ?? ''])).toEqual([
      ['Forwarded.msg', ''],
      ['Forwarded.msg', 'Outer'],
      ['contract.pdf', 'Outer > Contract'],
      ['scan.bin', 'Outer > Contract'],
    ])
    const middle = await open(await save(0), 'Forwarded.msg')
    expect(middle.listed.map((a) => a.name)).toEqual(['Forwarded.msg', 'contract.pdf', 'scan.bin'])
    expect(await middle.save(1)).toEqual(pdf)
    // a named property of the attached item is read in the saved file, through the map that came along
    const meeting: MsgSpec = { subject: 'Meet', messageClass: 'IPM.Appointment', appointment: { location: 'Room 4' } }
    const top = await open(msgFile({ subject: 'Fwd', appointment: { location: 'elsewhere' }, attachments: [{ name: 'm', message: meeting }] }), 'a.msg')
    expect(readMsg(await top.save(0)).event).toEqual({ location: 'Room 4' })
  })

  test('.msg past the depth that is read: the attached item is still offered', () => {
    let spec: MsgSpec = { subject: 'bottom' }
    for (let d = 0; d < 20; d++) spec = { subject: `level ${d}`, attachments: [{ name: 'next', message: spec }] }
    let m = readMsg(msgFile(spec))
    while (m.attachments[0]?.message) m = m.attachments[0].message
    expect(m.attachments.map((a) => [a.name, !!a.file])).toEqual([['next.msg', true]])
  })

  test('.msg: the size said for an attached item is that of the file saved: streams of 0, 4095, 4096 bytes and several MB, nested', async () => {
    const sized = (n: number): MsgSpec => ({ subject: `s${n}`, attachments: [{ name: 'f.bin', data: new Uint8Array(n).fill(1) }] })
    const specs = [sized(0), sized(1), sized(4095), sized(4096), sized(4097), sized(3 << 20), forwarded(forwarded(inner)), { subject: 'bare' }]
    const { info, attachments } = await openMail(msgFile({ subject: 'x', attachments: specs.map((message, k) => ({ name: `m${k}`, message })) }), 'msg')
    const items = info.attachments.filter((a) => !a.in)
    expect(items.length).toBe(specs.length)
    for (const [k, a] of items.entries()) expect([k, a.size]).toEqual([k, attachments[k].file!.write().length])
    // and of the items inside the saved ones
    for (const [k, a] of attachments.entries()) if (a.file) expect(info.attachments[k].size).toBe(a.file.write().length)
  })

  test('the size of a compound file is what the writer writes, also past the FAT sectors its header lists', () => {
    for (const lengths of [[], [0], [63], [64], [4095], [4096], [8 << 20], [20 << 20, 1, 5000], Array.from({ length: 3000 }, (_, k) => k * 7)]) {
      const kids = new Map(lengths.map((n, k) => [`s${k}`, { data: new Uint8Array(n) }]))
      expect(cfbSize(1 + kids.size, lengths)).toBe(writeCfb({ kids }).length)
    }
  })

  test('.msg: an item whose entries share their sectors, to be many times the file, is listed and not offered', async () => {
    const big = new Uint8Array(100_000).fill(3)
    const bytes = msgFile(forwarded({ subject: 'i', attachments: Array.from({ length: 20 }, (_, k) => ({ name: `f${k}`, data: k ? new Uint8Array(5000) : big })) }))
    // every stream entry of 5000 bytes is pointed at the chain of the large one, and given its size
    const dv = new DataView(bytes.buffer)
    const dir = (dv.getUint32(0x30, true) + 1) * 512
    const entries: number[] = []
    for (let at = dir; at + 128 <= bytes.length; at += 128) if (bytes[at + 0x42] === 2) entries.push(at)
    const large = entries.find((at) => dv.getUint32(at + 0x78, true) === big.length)!
    for (const at of entries) if (dv.getUint32(at + 0x78, true) === 5000) {
      dv.setUint32(at + 0x74, dv.getUint32(large + 0x74, true), true)
      dv.setUint32(at + 0x78, big.length, true)
    }
    const { info, blocks } = await open(bytes, 'a.msg')
    expect(info.mail.attachments.map((a: { name: string }) => a.name)).not.toContain('Forwarded.msg')
    expect(allText(blocks)).toContain('Attachments | Forwarded.msg')
  })

  test('.eml: the files of an attached message are offered under it, at any depth', async () => {
    const { listed, save } = await open(latin1(nested(1)), 'a.eml')
    expect(listed.map((a) => [a.name, a.in])).toEqual([
      ['Inner.eml', undefined],
      ['contract.pdf', { message: 0, path: ['level 0'] }],
    ])
    expect(await save(1)).toEqual(pdf)
    const three = (await open(latin1(nested(3)), 'a.eml')).listed
    expect(three.map((a) => a.in?.path.length ?? 0)).toEqual([0, 1, 2, 3])
    // past the depth that is read, the message is a file, and nothing more is listed
    const deep = (await open(latin1(nested(40)), 'a.eml')).listed
    expect(deep.length).toBeGreaterThan(20)
    expect(deep.at(-1)!.name).toBe('Inner.eml')
  })

  test('the names: two attached messages of one subject are two groups; names with path characters; no name', async () => {
    const part = (name: string, subject: string) => ['--m', 'Content-Type: message/rfc822', ...(name ? [`Content-Disposition: attachment; filename="${name}"`] : []), '', ...(subject ? [`Subject: ${subject}`] : []), 'Content-Type: multipart/mixed; boundary=i', '', '--i', '', 'x', '--i', 'Content-Type: application/pdf', 'Content-Disposition: attachment; filename="..\\\\..\\\\a/b.pdf"', '', '%PDF', '--i', 'Content-Type: application/pdf', 'Content-Disposition: attachment', '', '%PDF', '--i--']
    const { listed } = await open(latin1(['Subject: x', 'Content-Type: multipart/mixed; boundary=m', '', ...part('a.eml', 'Same'), ...part('', 'Same'), ...part('', ''), '--m--'].join('\r\n')), 'a.eml')
    expect(listed.filter((a) => !a.in).map((a) => a.name)).toEqual(['a.eml', 'Same.eml', 'message.eml'])
    expect(listed.filter((a) => a.in).map((a) => [a.in!.message, a.in!.path[0], a.name])).toEqual(
      [
        [0, 'Same'],
        [1, 'Same'],
        [2, '(no subject)'],
      ].flatMap(([n, s]) => [
        [n, s, '.._.._a_b.pdf'],
        [n, s, 'attachment-2.pdf'],
      ]),
    )
  })

  test('the RTF body of a message: the files of the messages attached to it are offered', async () => {
    const item = msgFile({ subject: 'Rich', rtf: compressRtf(latin1(String.raw`{\rtf1\ansi Words\par}`)), attachments: [{ name: 'Inner', message: inner }] })
    const { info, attachments } = await openMail(item, 'msg')
    // (the body's picture is not drawn there, so a logo that is not hidden would stay listed)
    expect(info.attachments.map((a) => a.name)).toEqual(['Inner.msg', 'contract.pdf', 'scan.bin'])
    expect(attachments[1].data).toEqual(pdf)
  })

  test('thousands of attachments in an attached message, and many attached items: read in a time that grows with their number', async () => {
    const time = async (bytes: Uint8Array, format: 'eml' | 'msg', n: number) => {
      const t = performance.now()
      const { info, attachments } = await openMail(bytes, format)
      expect(info.attachments.length).toBe(n)
      for (const a of attachments.slice(0, 50)) a.file?.write()
      return performance.now() - t
    }
    const many = (n: number) => latin1(nested(1, n))
    const items = (n: number) => msgFile({ subject: 'x', attachments: Array.from({ length: n }, (_, k) => ({ name: `m${k}`, message: { subject: 'i', attachments: [{ name: 'f', data: utf8('1') }] } })) })
    for (const [make, format, count] of [
      [many, 'eml', (n: number) => n + 1],
      [items, 'msg', (n: number) => n * 2],
    ] as const) {
      const small = await time(make(300), format, count(300))
      const large = await time(make(2400), format, count(2400))
      expect(large).toBeLessThan(Math.max(small, 100) * 20)
    }
  }, 60_000)
})

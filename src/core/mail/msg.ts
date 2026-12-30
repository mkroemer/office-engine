/**
 * Outlook items (.msg; .oft templates): a compound file of MAPI properties (MS-OXMSG). Fixed-size values are in the
 * `__properties_version1.0` stream, the others in `__substg1.0_<id><type>` streams; recipients, attachments and
 * attached items are storages of their own.
 */
import { Cfb } from '../legacy/cfb'
import { cfbSize, writeCfb, type CfbStorage } from '../legacy/cfb-write'
import { decode } from '../legacy/rtf/codepage'
import { fileName, metaCharset, parseAddresses, parseDate, parseEntity, PKCS7, readEml, signedContent } from './mime'
import { decompressRtf, unwrapRtf } from './rtf'
import type { EventTime, MailAddress, MailAttachment, MailBody, MailEvent, MailMessage } from './types'

const PT_SHORT = 0x0002
const PT_LONG = 0x0003
const PT_BOOLEAN = 0x000b
const PT_STRING8 = 0x001e
const PT_UNICODE = 0x001f
const PT_SYSTIME = 0x0040
const PT_BINARY = 0x0102

// property ids (MS-OXPROPS)
const SUBJECT = 0x0037
const MESSAGE_CLASS = 0x001a
const IMPORTANCE = 0x0017
const TRANSPORT_HEADERS = 0x007d
const SENT_REPRESENTING_NAME = 0x0042
const SENT_REPRESENTING_ADDRTYPE = 0x0064
const SENT_REPRESENTING_EMAIL = 0x0065
const SENT_REPRESENTING_SMTP = 0x5d02
const SENDER_NAME = 0x0c1a
const SENDER_ADDRTYPE = 0x0c1e
const SENDER_EMAIL = 0x0c1f
const SENDER_SMTP = 0x5d01
const DISPLAY_BCC = 0x0e02
const DISPLAY_CC = 0x0e03
const DISPLAY_TO = 0x0e04
const CLIENT_SUBMIT_TIME = 0x0039
const DELIVERY_TIME = 0x0e06
const CREATION_TIME = 0x3007
const LAST_MODIFICATION_TIME = 0x3008
const BODY = 0x1000
const RTF_COMPRESSED = 0x1009
const HTML = 0x1013
const INTERNET_CPID = 0x3fde
const MESSAGE_CODEPAGE = 0x3ffd
const MESSAGE_LOCALE_ID = 0x3ff1
const RECIPIENT_TYPE = 0x0c15
const DISPLAY_NAME = 0x3001
const ADDRTYPE = 0x3002
const EMAIL_ADDRESS = 0x3003
const SMTP_ADDRESS = 0x39fe
const ATTACH_DATA = 0x3701
const ATTACH_FILENAME = 0x3704
const ATTACH_METHOD = 0x3705
const ATTACH_LONG_FILENAME = 0x3707
const ATTACH_MIME_TAG = 0x370e
const ATTACH_CONTENT_ID = 0x3712
const ATTACH_CONTENT_LOCATION = 0x3713
const ATTACHMENT_HIDDEN = 0x7ffe

const ATTACH_EMBEDDED_MSG = 5

// named properties of meetings and appointments (MS-OXOCAL), in the set PSETID_Appointment
const APPOINTMENT_SET = '0220060000000000c000000000000046'
const LOCATION = 0x8208
const START_WHOLE = 0x820d
const END_WHOLE = 0x820e
const ALL_DAY = 0x8215
const RECURRING = 0x8223
const HOUR = 3600000
/** the class of an Outlook message file's root storage */
const MSG_CLSID = '0b0d020000000000c000000000000046'

/** attached items inside one another, at most */
const MAX_DEPTH = 16

const hex4 = (n: number) => n.toString(16).toUpperCase().padStart(4, '0')

const UTF8 = 65001

/** the Windows code page of a language (its LCID), for 8-bit text: Western (1252) for the languages not named */
export function lcidCodepage(lcid: number): number {
  const lang = lcid & 0x3ff
  if (lang === 0x04) return [0x0804, 0x1004].includes(lcid & 0xffff) ? 936 : 950
  if (lang === 0x1a) return [0x0c1a, 0x1c1a, 0x301a].includes(lcid & 0xffff) ? 1251 : 1250
  const by: Record<number, number> = {
    // Cyrillic
    0x19: 1251, 0x22: 1251, 0x02: 1251, 0x23: 1251, 0x2f: 1251, 0x3f: 1251, 0x40: 1251, 0x44: 1251, 0x50: 1251,
    // Central European
    0x15: 1250, 0x05: 1250, 0x0e: 1250, 0x1b: 1250, 0x24: 1250, 0x18: 1250, 0x1c: 1250,
    // Baltic
    0x27: 1257, 0x26: 1257, 0x25: 1257,
    0x08: 1253, 0x1f: 1254, 0x2c: 1254, 0x0d: 1255, 0x01: 1256, 0x29: 1256, 0x20: 1256, 0x2a: 1258, 0x1e: 874, 0x11: 932, 0x12: 949,
  }
  return by[lang] ?? 1252
}

/** the MAPI properties of one object (the message, a recipient, an attachment): a storage of the compound file */
class Props {
  private fixed = new Map<number, { type: number; at: number }>()
  private dv: DataView
  /** the code page of 8-bit strings */
  private codepage = 1252
  /** the code page of the body (its HTML bytes, its 8-bit text), when the item says one */
  private internet?: number

  /** `dir`: the storage's path with a trailing "/" ('' for the root); `skip`: the size of the property stream's header */
  constructor(private cfb: Cfb, private dir: string, skip: number) {
    const s = cfb.stream(dir + '__properties_version1.0') ?? new Uint8Array(0)
    this.dv = new DataView(s.buffer, s.byteOffset, s.byteLength)
    for (let p = skip; p + 16 <= s.length; p += 16) {
      const tag = this.dv.getUint32(p, true)
      this.fixed.set(tag >>> 16, { type: tag & 0xffff, at: p + 8 })
    }
    // (as Outlook writes them, and Apache POI reads them: the strings in the message's code page, else its language's;
    // the Internet code page is the body's, and may say UTF-8 while the strings are not)
    const lcid = this.long(MESSAGE_LOCALE_ID)
    const internet = this.long(INTERNET_CPID)
    this.internet = internet || undefined
    this.codepage = this.long(MESSAGE_CODEPAGE) || (lcid ? lcidCodepage(lcid) : undefined) || (internet && internet !== UTF8 ? internet : undefined) || 1252
  }

  /** text in the code page of the message (also of an attachment or recipient, which have none of their own) */
  setCodepage(cp: number) {
    if (!this.fixed.has(MESSAGE_CODEPAGE) && !this.fixed.has(MESSAGE_LOCALE_ID) && !this.fixed.has(INTERNET_CPID)) this.codepage = cp
  }

  /** the code page of the HTML body's bytes */
  get htmlCp(): number {
    return this.internet ?? this.codepage
  }

  /** the plain-text body: an 8-bit one is in the Internet code page, unless that says UTF-8 (Outlook writes it in the message's) */
  body(id: number): string {
    const ansi = this.internet && this.internet !== UTF8 && !this.cfb.has(`${this.dir}__substg1.0_${hex4(id)}${hex4(PT_UNICODE)}`) ? this.cfb.stream(`${this.dir}__substg1.0_${hex4(id)}${hex4(PT_STRING8)}`) : undefined
    return ansi ? decode(ansi, this.internet!).replace(/\0+$/, '') : this.str(id)
  }

  get cp(): number {
    return this.codepage
  }

  long(id: number): number | undefined {
    const f = this.fixed.get(id)
    if (!f) return undefined
    if (f.type === PT_LONG) return this.dv.getInt32(f.at, true)
    if (f.type === PT_SHORT) return this.dv.getInt16(f.at, true)
    return undefined
  }

  bool(id: number): boolean {
    const f = this.fixed.get(id)
    return !!f && f.type === PT_BOOLEAN && this.dv.getUint8(f.at) !== 0
  }

  time(id: number): Date | undefined {
    const f = this.fixed.get(id)
    if (!f || f.type !== PT_SYSTIME) return undefined
    const ticks = this.dv.getUint32(f.at + 4, true) * 4294967296 + this.dv.getUint32(f.at, true)
    if (!ticks) return undefined
    // 100 ns intervals since 1601-01-01
    const d = new Date(ticks / 10000 - 11644473600000)
    return Number.isNaN(d.getTime()) ? undefined : d
  }

  bytes(id: number): Uint8Array | undefined {
    return this.cfb.stream(`${this.dir}__substg1.0_${hex4(id)}${hex4(PT_BINARY)}`)
  }

  str(id: number): string {
    const uni = this.cfb.stream(`${this.dir}__substg1.0_${hex4(id)}${hex4(PT_UNICODE)}`)
    if (uni) return new TextDecoder('utf-16le').decode(uni).replace(/\0+$/, '')
    const ansi = this.cfb.stream(`${this.dir}__substg1.0_${hex4(id)}${hex4(PT_STRING8)}`)
    if (ansi) return decode(ansi, this.codepage).replace(/\0+$/, '')
    return ''
  }
}

/** an Exchange address ("/O=EXCHANGELABS/OU=…/CN=RECIPIENTS/CN=…"): not one to show */
const exchangeDn = (addr: string) => /^\/o=/i.test(addr)

function address(name: string, addr: string): MailAddress {
  const a = exchangeDn(addr) ? '' : addr.trim()
  const n = name.trim()
  return { name: n === a ? '' : n, addr: a }
}

/** Outlook's display strings ("Ann Lee; Bob"): names only */
const displayNames = (s: string): MailAddress[] =>
  s
    .split(';')
    .map((x) => x.trim())
    .filter(Boolean)
    .map((name) => ({ name, addr: '' }))

/**
 * An attached item's storage as a .msg file of its own (MS-OXMSG): all it holds as it is, so nothing of it is lost;
 * its property stream with the longer header of a file's item (8 reserved bytes more), and the file's map of named
 * properties, which the attached items share. Its size is known without a byte being copied.
 *
 * None for an item whose streams add up to more than the file holds: entries of a damaged or crafted file that share
 * their sectors, which written out would be many times the file.
 */
function itemFile(cfb: Cfb, dir: string): MailAttachment['file'] {
  const root: CfbStorage = { clsid: MSG_CLSID, kids: new Map() }
  const properties = dir + '/__properties_version1.0'
  const streams: { into: CfbStorage; name: string; path: string }[] = []
  const copy: [string, CfbStorage][] = [[dir, root]]
  let entries = 1
  if (cfb.has('__nameid_version1.0')) {
    const names: CfbStorage = { kids: new Map() }
    root.kids.set('__nameid_version1.0', names)
    copy.push(['__nameid_version1.0', names])
    entries++
  }
  while (copy.length) {
    const [path, into] = copy.pop()!
    for (const e of cfb.children(path)) {
      entries++
      if (e.type === 'storage') {
        const inner: CfbStorage = { clsid: e.clsid, kids: new Map() }
        into.kids.set(e.name, inner)
        copy.push([e.path, inner])
      } else if (e.path.toLowerCase() !== properties.toLowerCase()) streams.push({ into, name: e.name, path: e.path })
    }
  }
  const own = cfb.streamLength(properties)
  // (the property stream is written whether or not the item has one)
  if (own === undefined) entries++
  const length = Math.max(32, (own ?? 24) + 8)
  const lengths = streams.map((s) => cfb.streamLength(s.path)!)
  if (lengths.reduce((n, l) => n + l, own ?? 0) > cfb.bytes.length) return undefined
  lengths.push(length)
  return {
    size: cfbSize(entries, lengths),
    write: () => {
      for (const s of streams) s.into.kids.set(s.name, { data: cfb.stream(s.path)! })
      const from = cfb.stream(properties) ?? new Uint8Array(24)
      const props = new Uint8Array(length)
      props.set(from.subarray(0, 24))
      props.set(from.subarray(24), 32)
      root.kids.set('__properties_version1.0', { data: props })
      return writeCfb(root)
    },
  }
}

class MsgReader {
  /** the property id each named property of the appointment set has in this file, by its number in the set */
  private names?: Map<number, number>

  constructor(private cfb: Cfb) {}

  /** MS-OXMSG 2.2.3: entries of 8 bytes, a number or name, then the property set and kind, then the property's index */
  private named(lid: number): number {
    if (!this.names) {
      this.names = new Map()
      const sets = this.cfb.stream('__nameid_version1.0/__substg1.0_00020102') ?? new Uint8Array(0)
      const entries = this.cfb.stream('__nameid_version1.0/__substg1.0_00030102') ?? new Uint8Array(0)
      const dv = new DataView(entries.buffer, entries.byteOffset, entries.byteLength)
      for (let p = 0; p + 8 <= entries.length; p += 8) {
        const of = dv.getUint16(p + 4, true)
        // (a property known by a number, of a set of the file's list: the first two sets are not listed)
        const at = ((of >> 1) - 3) * 16
        if (of & 1 || at < 0) continue
        const set = Array.from(sets.subarray(at, at + 16), (b) => b.toString(16).padStart(2, '0')).join('')
        if (set === APPOINTMENT_SET) this.names.set(dv.getUint32(p, true), 0x8000 + dv.getUint16(p + 6, true))
      }
    }
    return this.names.get(lid) ?? -1
  }

  /** the time and place of a meeting or appointment item (its times are instants) */
  private event(p: Props): MailEvent | undefined {
    const time = (lid: number) => {
      const d = p.time(this.named(lid))
      return d && { ms: d.getTime(), utc: true }
    }
    let [start, end]: (EventTime | undefined)[] = [time(START_WHOLE), time(END_WHOLE)]
    if (p.bool(this.named(ALL_DAY))) {
      // whole days: the item has the instants of midnight where it was made. The date of one is that of 13 hours
      // later, right for the zones from UTC−10 to UTC+13
      const date = (t: EventTime | undefined) => t && { ms: Math.floor((t.ms + 13 * HOUR) / (24 * HOUR)) * 24 * HOUR, day: true }
      start = date(start)
      end = date(end)
    }
    const id = this.named(LOCATION)
    const location = id < 0 ? '' : p.str(id)
    if (!start && !location) return undefined
    return { ...(start ? { start } : {}), ...(end ? { end } : {}), ...(location ? { location } : {}), ...(p.bool(this.named(RECURRING)) ? { repeats: true } : {}) }
  }

  /** the storages of recipients or attachments in `dir`, in their order (the hex number their names end with) */
  private storages(dir: string, prefix: RegExp) {
    return this.cfb
      .children(dir.replace(/\/$/, ''))
      .filter((e) => e.type === 'storage' && prefix.test(e.name))
      .sort((a, b) => parseInt(a.name.slice(a.name.indexOf('#') + 1), 16) - parseInt(b.name.slice(b.name.indexOf('#') + 1), 16))
  }

  /** the item in storage `dir` (its property stream's header: 32 bytes for the file's item, 24 for an attached one) */
  read(dir: string, depth: number): MailMessage {
    const p = new Props(this.cfb, dir, depth ? 24 : 32)
    const headers = p.str(TRANSPORT_HEADERS)
    const mime = headers ? parseEntity(headers.replace(/\r?\n?$/, '\r\n\r\n')) : null
    const mimeHeader = (name: string) => mime?.headers.find((h) => h[0] === name)?.[1] ?? ''

    const recipients = { to: [] as MailAddress[], cc: [] as MailAddress[], bcc: [] as MailAddress[] }
    for (const e of this.storages(dir, /^__recip_version1\.0_#/i)) {
      const r = new Props(this.cfb, e.path + '/', 8)
      r.setCodepage(p.cp)
      // (1 To, 2 Cc, 3 Bcc; 0 is the sender's own row; the high bits say how it was delivered)
      const type = (r.long(RECIPIENT_TYPE) ?? 1) & 0xf
      const smtp = r.str(SMTP_ADDRESS)
      const email = r.str(EMAIL_ADDRESS)
      const a = address(r.str(DISPLAY_NAME), smtp || (r.str(ADDRTYPE).toUpperCase() !== 'EX' ? email : ''))
      if (!a.name && !a.addr) continue
      const list = type === 1 ? recipients.to : type === 2 ? recipients.cc : type === 3 ? recipients.bcc : null
      if (list) list.push(a)
    }
    // no recipient storages (some writers): the transport headers, else Outlook's display strings
    const fallback = (list: MailAddress[], name: string, display: number) =>
      list.length ? list : mimeHeader(name) ? parseAddresses(mimeHeader(name)) : displayNames(p.str(display))

    const smtpOf = (smtp: number, type: number, email: number) => p.str(smtp) || (p.str(type).toUpperCase() === 'SMTP' ? p.str(email) : '') || (exchangeDn(p.str(email)) ? '' : p.str(email))
    let from = [address(p.str(SENT_REPRESENTING_NAME), smtpOf(SENT_REPRESENTING_SMTP, SENT_REPRESENTING_ADDRTYPE, SENT_REPRESENTING_EMAIL))]
    if (!from[0].name && !from[0].addr) from = [address(p.str(SENDER_NAME), smtpOf(SENDER_SMTP, SENDER_ADDRTYPE, SENDER_EMAIL))]
    if (!from[0].addr && mimeHeader('from')) {
      const h = parseAddresses(mimeHeader('from'))
      if (h.length) from = [{ name: from[0].name || h[0].name, addr: h[0].addr }]
    }
    if (!from[0].name && !from[0].addr) from = []

    const date = p.time(CLIENT_SUBMIT_TIME) ?? p.time(DELIVERY_TIME) ?? parseDate(mimeHeader('date')) ?? p.time(CREATION_TIME) ?? p.time(LAST_MODIFICATION_TIME)
    const importance = p.long(IMPORTANCE)
    const itemClass = p.str(MESSAGE_CLASS)
    const event = /^IPM\.(?:Schedule\.Meeting|Appointment)/i.test(itemClass) ? this.event(p) : undefined
    const msg: MailMessage = {
      subject: p.str(SUBJECT),
      from,
      to: fallback(recipients.to, 'to', DISPLAY_TO),
      cc: fallback(recipients.cc, 'cc', DISPLAY_CC),
      bcc: fallback(recipients.bcc, 'bcc', DISPLAY_BCC),
      ...(date ? { date } : {}),
      body: this.body(p),
      attachments: [],
      ...(importance === 2 ? { importance: 'high' as const } : importance === 0 ? { importance: 'low' as const } : {}),
      ...(itemClass && !/^IPM\.Note$/i.test(itemClass) ? { itemClass } : {}),
      ...(event ? { event } : {}),
    }
    for (const e of this.storages(dir, /^__attach_version1\.0_#/i)) {
      const a = this.attachment(e.path + '/', p.cp, depth)
      if (a) msg.attachments.push(a)
    }
    // S/MIME signed in clear: the item has the body, and one attachment (smime.p7m) is the whole message as it was sent,
    // its attachments with it: those are the ones the item has
    if (/^IPM\.Note\.(?:SMIME|Secure)\.MultipartSigned/i.test(itemClass)) {
      const whole = msg.attachments.find((a) => a.data && /^multipart\/signed\b/i.test(a.type))
      if (whole?.data) {
        const signed = readEml(whole.data)
        if (signed.body.length || signed.attachments.length) {
          if (!msg.body.length) msg.body = signed.body
          msg.attachments = [...msg.attachments.filter((a) => a !== whole), ...signed.attachments]
        }
      }
    }
    // S/MIME: the message is the item's one attachment (smime.p7m). Signed only, it is read from there; else it is encrypted
    if (/^IPM\.Note\.(?:SMIME|Secure)(?!\.MultipartSigned)/i.test(itemClass)) {
      const p7m = msg.attachments.find((a) => a.data && (PKCS7.test(a.type.split(';')[0].trim()) || /\.p7m$/i.test(a.name)))
      const inside = p7m?.data ? signedContent(p7m.data) : null
      const signed = inside ? readEml(inside) : null
      // (signed, but nothing in it to show: the item as it is, smime.p7m to be saved)
      if (signed && (signed.body.length || signed.attachments.length)) {
        msg.body = signed.body
        msg.attachments = signed.attachments
      } else if (!inside) msg.encrypted = true
    }
    return msg
  }

  /** the body: HTML (PR_HTML, else the HTML the RTF body wraps), else the RTF itself, else the plain text */
  private body(p: Props): MailBody[] {
    const html = p.bytes(HTML)
    if (html?.length) return [{ html: htmlText(html, p.htmlCp) }]
    const htmlStr = p.str(HTML)
    if (htmlStr) return [{ html: htmlStr }]
    const text = p.body(BODY)
    const compressed = p.bytes(RTF_COMPRESSED)
    if (compressed?.length) {
      try {
        const rtf = unwrapRtf(decompressRtf(compressed))
        // (a plain-text body wrapped in RTF: PR_BODY is the same text, without the RTF's guesses)
        if ('html' in rtf) return [rtf]
        if ('rtf' in rtf) return [text ? { rtf: rtf.rtf, text } : rtf]
        return [{ text: text || rtf.text }]
      } catch {
        // damaged: the plain text
      }
    }
    return text ? [{ text }] : []
  }

  private attachment(dir: string, cp: number, depth: number): MailAttachment | null {
    const a = new Props(this.cfb, dir, 8)
    a.setCodepage(cp)
    const method = a.long(ATTACH_METHOD)
    const name = fileName(a.str(ATTACH_LONG_FILENAME) || a.str(ATTACH_FILENAME) || a.str(DISPLAY_NAME))
    const cid = a.str(ATTACH_CONTENT_ID).replace(/^<|>$/g, '')
    const location = a.str(ATTACH_CONTENT_LOCATION)
    const type = a.str(ATTACH_MIME_TAG).toLowerCase()
    const common = { ...(cid ? { cid } : {}), ...(location ? { location } : {}), ...(a.bool(ATTACHMENT_HIDDEN) ? { hidden: true } : {}) }
    const inner = `${dir}__substg1.0_${hex4(ATTACH_DATA)}000D`
    if (this.cfb.has(inner)) {
      if (method === ATTACH_EMBEDDED_MSG) {
        // (past the depth that is read, still a file to save)
        const message = depth < MAX_DEPTH ? this.read(inner + '/', depth + 1) : undefined
        const called = name || fileName(message?.subject || '') || 'message'
        const saved = itemFile(this.cfb, inner)
        return { name: /\.msg$/i.test(called) ? called : `${called}.msg`, type: 'application/vnd.ms-outlook', ...(saved ? { file: saved } : {}), ...(message ? { message } : {}), ...common }
      }
      // an OLE object (a document Outlook shows as an object): not read
      return null
    }
    const data = a.bytes(ATTACH_DATA)
    if (!data) return null
    return { name: name || `attachment.${type.split('/')[1] ?? 'bin'}`, type, data, ...common }
  }
}

/** the text of an HTML body stored as bytes: in its <meta> charset, else the item's code page */
function htmlText(b: Uint8Array, cp: number): string {
  const meta = metaCharset(b)
  if (meta) {
    try {
      return new TextDecoder(meta).decode(b)
    } catch {
      // unknown label: the code page
    }
  }
  return decode(b, cp)
}

/** the compound file is an Outlook item: a message's property stream and a message class or subject */
export function isMsgCfb(cfb: Cfb): boolean {
  return cfb.has('__properties_version1.0') && (cfb.has('__substg1.0_001A001F') || cfb.has('__substg1.0_001A001E') || cfb.has('__nameid_version1.0'))
}

/** Reads an Outlook item (the bytes of a .msg / .oft file). */
export function readMsg(bytes: Uint8Array): MailMessage {
  const cfb = Cfb.open(bytes)
  if (!isMsgCfb(cfb)) throw new Error('Not an Outlook item (.msg)')
  return new MsgReader(cfb).read('', 0)
}

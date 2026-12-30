/**
 * The meetings of a calendar file (RFC 5545), as far as a message's header shows them: what, when, where, who invites.
 * A time is kept as the file says it: an instant (UTC), or what a clock shows in the zone the file names. A zone's
 * rules (VTIMEZONE) are not worked out: its time is shown under its name, not moved to the reader's.
 */
import { CALENDAR_LIMITS } from '../limits'
import { bytesOf, decodeCharset, binary, parseAddresses } from './mime'
import type { EventTime, MailEvent } from './types'

const DAY = 86400000

/** the text of a calendar, its folded lines put together (RFC 5545, 3.1: by octets, a character may be folded apart) */
function unfolded(data: Uint8Array, charset: string | undefined): string {
  const fold = /\r?\n[ \t]/g
  // (a byte order mark says UTF-8 whatever charset the part names, and is no part of the first line)
  if (data[0] === 0xef && data[1] === 0xbb && data[2] === 0xbf) {
    data = data.subarray(3)
    charset = 'utf-8'
  }
  const utf16 = (data[0] === 0xff && data[1] === 0xfe) || (data[0] === 0xfe && data[1] === 0xff)
  if (utf16) return decodeCharset(data, data[0] === 0xff ? 'utf-16le' : 'utf-16be').replace(fold, '')
  return decodeCharset(bytesOf(binary(data).replace(fold, '')), charset)
}

/** a content line: its name upper-cased, its parameters, its value as written */
function contentLine(line: string): { name: string; params: Map<string, string>; value: string } | null {
  const name = /^[A-Za-z0-9-]+(?=[;:])/.exec(line)?.[0]
  if (!name) return null
  // (the value starts at the first colon outside quotes, a parameter at each semicolon)
  const cuts = [name.length]
  let quoted = false
  let k = name.length
  for (; k < line.length; k++) {
    const c = line[k]
    if (c === '"') quoted = !quoted
    else if (!quoted && c === ':') break
    else if (!quoted && c === ';' && k > name.length) cuts.push(k)
  }
  if (k >= line.length) return null
  cuts.push(k)
  const params = new Map<string, string>()
  for (let i = 0; i + 1 < cuts.length; i++) {
    const p = line.slice(cuts[i] + 1, cuts[i + 1])
    const eq = p.indexOf('=')
    if (eq < 0) continue
    // (RFC 6868: a quote and a line break in a parameter)
    const v = p.slice(eq + 1).replace(/^"(.*)"$/, '$1').replace(/\^([n'^])/g, (_, x: string) => (x === 'n' ? '\n' : x === "'" ? '"' : '^'))
    params.set(p.slice(0, eq).toUpperCase(), v)
  }
  return { name: name.toUpperCase(), params, value: line.slice(k + 1) }
}

/** a text shown on one line: no line breaks or other control characters, and not without end */
const oneLine = (s: string) =>
  s
    // eslint-disable-next-line no-control-regex
    .replace(/[\x00-\x20\x7f\u2028\u2029\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069]+/g, ' ')
    .trim()
    .slice(0, CALENDAR_LIMITS.text)

/** a TEXT value (RFC 5545, 3.3.11): its escapes undone */
const unescaped = (s: string) => oneLine(s.replace(/\\([\\;,nN])/g, (_, c: string) => (c === 'n' || c === 'N' ? '\n' : c)))

/** DATE or DATE-TIME (3.3.4, 3.3.5); undefined for anything else, a day its month does not have included */
function time(value: string, tzid: string | undefined): EventTime | undefined {
  const m = /^(\d{4})(\d\d)(\d\d)(?:T(\d\d)(\d\d)(\d\d)(Z)?)?$/i.exec(value.trim())
  if (!m) return undefined
  const [y, mo, d, h, mi, s] = [1, 2, 3, 4, 5, 6].map((i) => Number(m[i] ?? 0))
  // (a leap second is shown as the one before it)
  const ms = Date.UTC(y, mo - 1, d, h, mi, Math.min(59, s))
  if (y < 1601 || h > 23 || mi > 59 || s > 60 || new Date(ms).getUTCMonth() !== mo - 1 || new Date(ms).getUTCDate() !== d) return undefined
  if (m[4] === undefined) return { ms, day: true }
  if (m[7]) return { ms, utc: true }
  const zone = oneLine(tzid?.replace(/^\//, '') ?? '')
  return { ms, ...(zone ? { zone } : {}) }
}

/** DURATION (3.3.6) in milliseconds; a negative one is none for an event */
function duration(value: string): number | undefined {
  const m = /^\+?P(?:(\d{1,6})W|(?:(\d{1,6})D)?(?:T(?:(\d{1,6})H)?(?:(\d{1,6})M)?(?:(\d{1,6})S)?)?)$/i.exec(value.trim())
  if (!m) return undefined
  const [w, d, h, mi, s] = [1, 2, 3, 4, 5].map((i) => Number(m[i] ?? 0))
  return (w * 7 + d) * DAY + ((h * 60 + mi) * 60 + s) * 1000
}

/**
 * The events (VEVENT) of a calendar, each with a key that is the same for the same event of another copy of the
 * calendar, and whether the calendar is a scheduling message (it has a METHOD other than PUBLISH, which is how a
 * calendar is exported); none for a file that is not one, or is past `CALENDAR_LIMITS.bytes`.
 */
export function readCalendar(data: Uint8Array, charset?: string): { key: string; event: MailEvent; scheduled: boolean }[] {
  if (data.length > CALENDAR_LIMITS.bytes) return []
  const out: { id: string; event: MailEvent }[] = []
  // the components open at the line: BEGIN:VCALENDAR, BEGIN:VEVENT, BEGIN:VALARM…
  const open: string[] = []
  let method = ''
  let event: MailEvent | null = null
  let id = ''
  let lasts: number | undefined
  for (const line of unfolded(data, charset).split(/\r?\n/)) {
    // (only these are read: an attachment written into the calendar is a line of megabytes)
    if (!/^(?:BEGIN|END|METHOD|STATUS|UID|RECURRENCE-ID|SUMMARY|LOCATION|ORGANIZER|DTSTART|DTEND|DURATION|RRULE|RDATE)[;:]/i.test(line)) continue
    const l = contentLine(line)
    if (!l) continue
    if (l.name === 'BEGIN') {
      open.push(l.value.trim().toUpperCase())
      if (open.length === 2 && open[0] === 'VCALENDAR' && open[1] === 'VEVENT') {
        event = {}
        id = ''
        lasts = undefined
      }
      continue
    }
    if (l.name === 'END') {
      if (open.pop() !== 'VEVENT' || open.length !== 1 || !event) continue
      const { start } = event
      if (start && !event.end && lasts !== undefined && lasts > 0) {
        const ms = start.ms + lasts
        if (ms < Date.UTC(10000, 0, 1)) event.end = { ...start, ms }
      }
      if (start || event.summary || event.location) out.push({ id, event })
      event = null
      continue
    }
    if (l.name === 'METHOD' && open.length === 1) method = l.value.trim().toUpperCase()
    // (an alarm has a summary and a duration of its own: only what stands in the event itself)
    if (!event || open.length !== 2) continue
    switch (l.name) {
      case 'UID':
      case 'RECURRENCE-ID':
        id += line
        break
      case 'SUMMARY':
        event.summary = unescaped(l.value)
        break
      case 'LOCATION':
        event.location = unescaped(l.value)
        break
      case 'STATUS':
        if (l.value.trim().toUpperCase() === 'CANCELLED') event.canceled = true
        break
      case 'RRULE':
      case 'RDATE':
        event.repeats = true
        break
      case 'DTSTART':
        event.start = time(l.value, l.params.get('TZID'))
        break
      case 'DTEND':
        event.end = time(l.value, l.params.get('TZID'))
        break
      case 'DURATION':
        lasts = duration(l.value)
        break
      case 'ORGANIZER': {
        const address = /^mailto:(.*)$/i.exec(l.value.trim())?.[1] ?? ''
        const who = { name: oneLine(l.params.get('CN') ?? ''), addr: oneLine(parseAddresses(address)[0]?.addr ?? '') }
        if (who.name === who.addr) who.name = ''
        if (who.name || who.addr) event.organizer = who
        break
      }
    }
  }
  // (METHOD may stand after the events)
  const scheduled = !!method && method !== 'PUBLISH'
  return out.map(({ id, event }) => {
    if (method === 'CANCEL') event.canceled = true
    return { key: id + JSON.stringify(event), event, scheduled }
  })
}

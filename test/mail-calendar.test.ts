/** The calendar part of a meeting invitation (#276): kept as an attachment, its time and place in the message's header. */
import { describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { CALENDAR_LIMITS } from '../src/core/limits'
import { openMail, readEml, readMsg } from '../src/core/mail'
import { formatWhen } from '../src/core/mail/docx'
import { readCalendar } from '../src/core/mail/ics'
import { Engine } from '../src/core/worker/engine'
import { b64, compressRtf, latin1, msgFile, utf8 } from './mail-builder'

async function open(bytes: Uint8Array, name: string, params: Record<string, unknown> = {}) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info = await engine.open(new Blob([bytes as Uint8Array<ArrayBuffer>]), { name, mail: { locale: 'en-GB' }, ...params })
  await engine.call('docx.start', [])
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  return { engine, info, blocks }
}

const textOf = (b: Block): string =>
  b.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('') : b.t === 'tbl' ? b.rows.map((r) => r.cells.map((c) => c.blocks.map(textOf).join('/')).join(' | ')).join('\n') : ''
const allText = (blocks: Block[]) => blocks.map(textOf).join('\n')

const eml = (headers: string[], body: string) => latin1([...headers, '', body].join('\r\n'))
const calendar = (event: string[], head: string[] = ['METHOD:REQUEST']) => ['BEGIN:VCALENDAR', 'VERSION:2.0', ...head, 'BEGIN:VEVENT', ...event, 'END:VEVENT', 'END:VCALENDAR', ''].join('\r\n')
const read = (event: string[], head?: string[]) => readCalendar(utf8(calendar(event, head))).map((x) => x.event)

/** an invitation as Exchange and Outlook send it: the calendar is the third alternative */
const invitation = (ics: string, extra: string[] = []) =>
  eml(
    ['From: Ann <ann@x.org>', 'Subject: Planning', 'Content-Type: multipart/mixed; boundary=m'],
    [
      '--m',
      'Content-Type: multipart/alternative; boundary=b',
      '',
      '--b',
      'Content-Type: text/plain; charset=utf-8',
      '',
      'You are invited.',
      '--b',
      'Content-Type: text/html; charset=utf-8',
      '',
      '<p>You are invited.</p>',
      '--b',
      'Content-Type: text/calendar; charset=utf-8; method=REQUEST',
      'Content-Transfer-Encoding: base64',
      '',
      b64(utf8(ics)),
      '--b--',
      ...extra,
      '--m--',
    ].join('\r\n'),
  )

const MEETING = [
  'UID:1@x',
  'SUMMARY:Planning\\, next year',
  'DTSTART;TZID=W. Europe Standard Time:20261103T101500',
  'DTEND;TZID=W. Europe Standard Time:20261103T111500',
  'LOCATION:Room 4\\; second floor',
  'ORGANIZER;CN="Lee, Mei":mailto:mei@x.org',
]

describe('mail: meeting invitations', () => {
  test('the calendar part is an attachment, invite.ics, saved as it was sent; the header says what, when, where and who', async () => {
    const ics = calendar(MEETING)
    const { engine, info, blocks } = await open(invitation(ics), 'a.eml')
    expect((info as any).mail.attachments).toEqual([{ name: 'invite.ics', type: 'text/calendar', size: utf8(ics).length }])
    expect(await ((await engine.call('mail.attachment', [0])) as Blob).text()).toBe(ics)
    const text = allText(blocks)
    expect(text).toContain('Event | Planning, next year')
    expect(text).toMatch(/When \| Tuesday,? 3 November 2026.*10:15\s*–\s*11:15 \(W\. Europe Standard Time\)/)
    expect(text).toContain('Where | Room 4; second floor')
    expect(text).toContain('Organizer | Lee, Mei <mei@x.org>')
    expect(text).toContain('Attachments | invite.ics')
    expect(text).toContain('You are invited.')
  })

  test('the same calendar attached as well (application/ics) is listed once; another one is listed beside it', () => {
    const ics = calendar(MEETING)
    const attached = (content: string) => ['--m', 'Content-Type: application/ics; name="invite.ics"', 'Content-Disposition: attachment; filename="invite.ics"', 'Content-Transfer-Encoding: base64', '', b64(utf8(content))]
    expect(readEml(invitation(ics, attached(ics))).attachments.map((a) => [a.name, a.type])).toEqual([['invite.ics', 'application/ics']])
    expect(readEml(invitation(ics, attached(ics + 'X-OTHER:1\r\n'))).attachments.map((a) => a.type)).toEqual(['text/calendar', 'application/ics'])
  })

  test('the same event in two copies of the calendar is said once', async () => {
    const attached = ['--m', 'Content-Type: application/ics', 'Content-Disposition: attachment; filename="invite.ics"', '', calendar(MEETING) + 'X-OTHER:1']
    const { blocks } = await open(invitation(calendar(MEETING), attached), 'a.eml')
    expect(allText(blocks).match(/When \|/g)?.length).toBe(1)
  })

  test('a calendar that is only attached, told by its name; one in a multipart/alternative with no other form', async () => {
    const plain = eml(['Subject: x', 'Content-Type: multipart/mixed; boundary=m'], ['--m', '', 'see attached', '--m', 'Content-Type: application/octet-stream', 'Content-Disposition: attachment; filename="party.ICS"', '', calendar(MEETING), '--m--'].join('\r\n'))
    expect(allText((await open(plain, 'a.eml')).blocks)).toContain('Where | Room 4; second floor')
    const only = eml(['Subject: x', 'Content-Type: multipart/alternative; boundary=b'], ['--b', 'Content-Type: text/calendar', '', calendar(MEETING), '--b--'].join('\r\n'))
    expect(readEml(only).attachments.map((a) => a.name)).toEqual(['invite.ics'])
  })

  test('an attached calendar that invites to nothing (no METHOD, or PUBLISH) is only a file; one with a METHOD, or the invitation itself, is shown', async () => {
    const attached = (head: string[]) => eml(['Subject: x', 'Content-Type: multipart/mixed; boundary=m'], ['--m', '', 'see attached', '--m', 'Content-Type: text/calendar', 'Content-Disposition: attachment; filename="cal.ics"', '', calendar(MEETING, head), '--m--'].join('\r\n'))
    for (const head of [[], ['METHOD:PUBLISH']]) {
      const text = allText((await open(attached(head), 'a.eml')).blocks)
      expect(text).not.toContain('When |')
      expect(text).toContain('Attachments | cal.ics')
    }
    expect(allText((await open(attached(['METHOD:REQUEST']), 'a.eml')).blocks)).toContain('When |')
    // the invitation: an alternative with no METHOD, also when the copy kept is the attached one
    const ics = calendar(MEETING, [])
    const copy = ['--m', 'Content-Type: application/octet-stream', 'Content-Disposition: attachment; filename="invite.ics"', '', ics]
    for (const extra of [[], copy]) {
      const { info, blocks } = await open(invitation(ics, extra), 'a.eml')
      expect(info).toMatchObject({ mail: { attachments: [{ name: 'invite.ics' }] } })
      expect((info as any).mail.attachments.length).toBe(1)
      expect(allText(blocks)).toContain('When |')
    }
  })

  test('a byte order mark is no part of the first line, whatever charset is named; METHOD may stand after the events', () => {
    const data = new Uint8Array([0xef, 0xbb, 0xbf, ...utf8(calendar(['SUMMARY:Caf\u00e9']))])
    for (const charset of [undefined, 'iso-8859-1', 'us-ascii']) expect(readCalendar(data, charset)[0]?.event.summary).toBe('Caf\u00e9')
    const late = 'BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nSUMMARY:a\r\nEND:VEVENT\r\nMETHOD:CANCEL\r\nEND:VCALENDAR'
    expect(readCalendar(utf8(late))[0]).toMatchObject({ scheduled: true, event: { canceled: true } })
  })

  test('lines folded by octets (inside a character), escapes, quoted parameters with a colon and a semicolon', () => {
    const bytes = utf8(calendar(['SUMMARY:Caf\u00e9 one\\ntwo \\\\ three', 'ORGANIZER;CN="a: b; c";ROLE=CHAIR:mailto:a@x.org']))
    // fold between the two octets of "é"
    const at = bytes.indexOf(0xc3) + 1
    const folded = new Uint8Array([...bytes.subarray(0, at), 13, 10, 32, ...bytes.subarray(at)])
    expect(readCalendar(folded).map((x) => x.event)).toEqual([{ summary: 'Caf\u00e9 one two \\ three', organizer: { name: 'a: b; c', addr: 'a@x.org' } }])
    // LF alone, a tab as the fold
    expect(readCalendar(latin1('BEGIN:VCALENDAR\nBEGIN:VEVENT\nSUMMARY:a\n\tb\nEND:VEVENT\nEND:VCALENDAR'))[0].event.summary).toBe('ab')
  })

  test('the charset of the part, and UTF-16 by its byte order mark', () => {
    expect(readCalendar(latin1(calendar(['SUMMARY:Caf\xe9'])), 'iso-8859-1')[0].event.summary).toBe('Caf\u00e9')
    const wide = new Uint8Array(Buffer.from('\ufeff' + calendar(['SUMMARY:Wide']), 'utf16le'))
    expect(readCalendar(wide)[0].event.summary).toBe('Wide')
  })

  test('times: UTC, a named zone, none, whole days with the end after the last, a duration; what is not a date is left out', () => {
    expect(read(['DTSTART:20261103T101500Z'])[0].start).toEqual({ ms: Date.UTC(2026, 10, 3, 10, 15), utc: true })
    expect(read(['DTSTART:20261103T101500'])[0].start).toEqual({ ms: Date.UTC(2026, 10, 3, 10, 15) })
    expect(read(['DTSTART;TZID=/Europe/Berlin:20261103T101500'])[0].start).toEqual({ ms: Date.UTC(2026, 10, 3, 10, 15), zone: 'Europe/Berlin' })
    expect(read(['DTSTART;VALUE=DATE:20261103', 'DTEND;VALUE=DATE:20261105'])[0]).toEqual({ start: { ms: Date.UTC(2026, 10, 3), day: true }, end: { ms: Date.UTC(2026, 10, 5), day: true } })
    expect(read(['DTSTART:20261103T230000Z', 'DURATION:P1DT2H30M'])[0].end).toEqual({ ms: Date.UTC(2026, 10, 5, 1, 30), utc: true })
    expect(read(['DTSTART;VALUE=DATE:20261103', 'DURATION:P1W'])[0].end).toEqual({ ms: Date.UTC(2026, 10, 10), day: true })
    for (const bad of ['20260231T100000', '20261103T250000', 'tomorrow', '2026-11-03']) expect(read(['SUMMARY:x', `DTSTART:${bad}`])[0].start).toBeUndefined()
    expect(read(['DTSTART:20261103T101500Z', 'DURATION:-PT1H'])[0].end).toBeUndefined()
  })

  test('how a time is shown', () => {
    const at = (h: number, more = {}) => ({ ms: Date.UTC(2026, 10, 3, h), ...more })
    expect(formatWhen(at(10), at(11), 'en-GB')).toMatch(/^Tuesday,? 3 November 2026\D+10:00\s*–\s*11:00$/)
    expect(formatWhen(at(10, { zone: 'A' }), at(11, { zone: 'B' }), 'en-GB')).toMatch(/^Tuesday.*10:00 \(A\) – Tuesday.*11:00 \(B\)$/)
    // an instant: in the zone of who reads, which is named
    expect(formatWhen(at(10, { utc: true }), undefined, 'en-GB')).toBe(
      new Intl.DateTimeFormat('en-GB', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric', hour: 'numeric', minute: '2-digit', timeZoneName: 'short' }).format(at(10).ms),
    )
    const day = (d: number) => ({ ms: Date.UTC(2026, 10, d), day: true })
    expect(formatWhen(day(3), day(4), 'en-GB')).toMatch(/^Tuesday,? 3 November 2026$/)
    expect(formatWhen(day(3), undefined, 'en-GB')).toMatch(/^Tuesday,? 3 November 2026$/)
    expect(formatWhen(day(3), day(5), 'en-GB')).toMatch(/^Tuesday,? 3 November\D*–\s*Wednesday,? 4 November 2026$/)
    // two zones: the end is said though its clock is earlier (Tokyo to Honolulu), and after an instant too
    expect(formatWhen(at(20, { zone: 'Asia/Tokyo' }), at(8, { zone: 'Pacific/Honolulu' }), 'en-GB')).toMatch(/20:00 \(Asia\/Tokyo\) – .*0?8:00 \(Pacific\/Honolulu\)$/)
    expect(formatWhen(at(20, { utc: true }), at(8, { zone: 'Pacific/Honolulu' }), 'en-GB')).toMatch(/ – .*0?8:00 \(Pacific\/Honolulu\)$/)
    // an end that is not after the start is not said
    expect(formatWhen(at(10), at(9), 'en-GB')).toMatch(/^Tuesday,? 3 November 2026\D+10:00$/)
    expect(formatWhen(at(10), undefined, 'x_not_a_locale')).toContain('2026')
  })

  test('canceled (by METHOD or STATUS), recurring; an alarm and a zone definition are not the event', async () => {
    expect(read(['SUMMARY:a'], ['METHOD:CANCEL'])[0].canceled).toBe(true)
    expect(read(['SUMMARY:a', 'STATUS:CANCELLED'])[0].canceled).toBe(true)
    const ics = [
      'BEGIN:VCALENDAR',
      'METHOD:CANCEL',
      'BEGIN:VTIMEZONE',
      'TZID:Z',
      'BEGIN:STANDARD',
      'DTSTART:16011028T030000',
      'RRULE:FREQ=YEARLY;BYDAY=-1SU;BYMONTH=10',
      'END:STANDARD',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'SUMMARY:Weekly',
      'DTSTART;TZID=Z:20261103T100000',
      'RRULE:FREQ=WEEKLY',
      'BEGIN:VALARM',
      'SUMMARY:Reminder',
      'DURATION:PT15M',
      'END:VALARM',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n')
    expect(readCalendar(utf8(ics)).map((x) => x.event)).toEqual([{ summary: 'Weekly', start: { ms: Date.UTC(2026, 10, 3, 10), zone: 'Z' }, repeats: true, canceled: true }])
    const { blocks } = await open(invitation(ics), 'a.eml')
    expect(allText(blocks)).toContain('Event | Weekly  Meeting canceled · Repeats')
  })

  test('several events: the first ones are shown and the number of the others said; the words are the ones given', async () => {
    const ics = ['BEGIN:VCALENDAR', ...Array.from({ length: CALENDAR_LIMITS.events + 3 }, (_, k) => [`BEGIN:VEVENT`, `UID:${k}`, `SUMMARY:Event ${k}`, 'END:VEVENT']).flat(), 'END:VCALENDAR'].join('\r\n')
    const { blocks } = await open(invitation(ics), 'a.eml', { mail: { texts: { event: 'Termin', moreEvents: 'Weitere Termine' } } })
    const text = allText(blocks)
    expect(text).toContain('Termin | Event 4')
    expect(text).not.toContain('Event 5')
    expect(text).toContain('Weitere Termine | 3')
  })

  test('not a calendar: no rows, the file still attached', async () => {
    const { info, blocks } = await open(invitation('BEGIN:VEVENT\r\nSUMMARY:outside\r\nEND:VEVENT\r\n'), 'a.eml')
    expect(allText(blocks)).not.toContain('Event |')
    expect((info as any).mail.attachments.map((a: { name: string }) => a.name)).toEqual(['invite.ics'])
  })

  test('hostile calendars are read in a time that grows with their length; past the limit they are not read', () => {
    const time = (ics: string) => {
      const data = latin1(ics)
      const t = performance.now()
      readCalendar(data)
      return performance.now() - t
    }
    const shapes: ((n: number) => string)[] = [
      // one line folded n times
      (n) => calendar(['SUMMARY:' + 'a\r\n '.repeat(n)]),
      // n events, n components left open, n parameters, a quote that is never closed
      (n) => 'BEGIN:VCALENDAR\r\n' + 'BEGIN:VEVENT\r\nSUMMARY:x\r\nEND:VEVENT\r\n'.repeat(n / 8),
      (n) => 'BEGIN:VCALENDAR\r\n' + 'BEGIN:VEVENT\r\n'.repeat(n / 4),
      (n) => calendar(['ORGANIZER' + ';A=b'.repeat(n) + ':mailto:a@x.org', 'SUMMARY;X="' + ';'.repeat(n)]),
    ]
    for (const make of shapes) {
      const [small, large] = [time(make(40_000)), time(make(320_000))]
      expect(large).toBeLessThan(Math.max(small, 5) * 24)
    }
    expect(readCalendar(new Uint8Array(CALENDAR_LIMITS.bytes + 1))).toEqual([])
  })

  test('an Outlook meeting request: its named properties give the time and place', async () => {
    const item = msgFile({
      subject: 'Planning',
      messageClass: 'IPM.Schedule.Meeting.Request',
      body: 'You are invited.',
      appointment: { start: new Date(Date.UTC(2026, 10, 3, 9, 15)), end: new Date(Date.UTC(2026, 10, 3, 10, 15)), location: 'Room 4', recurring: true },
    })
    expect(readMsg(item).event).toEqual({ start: { ms: Date.UTC(2026, 10, 3, 9, 15), utc: true }, end: { ms: Date.UTC(2026, 10, 3, 10, 15), utc: true }, location: 'Room 4', repeats: true })
    const { blocks } = await open(item, 'a.msg')
    const text = allText(blocks)
    expect(text).not.toContain('Event |')
    expect(text).toMatch(/When \| .*  Repeats/)
    expect(text).toContain(`When | ${formatWhen({ ms: Date.UTC(2026, 10, 3, 9, 15), utc: true }, { ms: Date.UTC(2026, 10, 3, 10, 15), utc: true }, 'en-GB')}`)
    expect(text).toContain('Where | Room 4')
    // not of an item that is no meeting
    expect(readMsg(msgFile({ subject: 'x', appointment: { location: 'Room 4' } })).event).toBeUndefined()
  })

  test('an all-day Outlook appointment is shown as its dates, from either side of UTC', async () => {
    // midnight of 3 to 5 November where the item was made: UTC+13, UTC+1, UTC, UTC−10
    for (const offset of [13, 1, 0, -10]) {
      const midnight = (d: number) => new Date(Date.UTC(2026, 10, d, -offset))
      const item = msgFile({ subject: 'Off', messageClass: 'IPM.Appointment', appointment: { start: midnight(3), end: midnight(5), allDay: true } })
      expect([offset, readMsg(item).event]).toEqual([offset, { start: { ms: Date.UTC(2026, 10, 3), day: true }, end: { ms: Date.UTC(2026, 10, 5), day: true } }])
    }
    const { blocks } = await open(msgFile({ subject: 'Off', messageClass: 'IPM.Appointment', appointment: { start: new Date(Date.UTC(2026, 10, 2, 23)), end: new Date(Date.UTC(2026, 10, 3, 23)), allDay: true } }), 'a.msg')
    expect(allText(blocks)).toMatch(/When \| Tuesday,? 3 November 2026$/m)
  })

  test('the RTF body of a message has the rows too', async () => {
    const { docx } = await openMail(msgFile({ subject: 'P', messageClass: 'IPM.Appointment', rtf: compressRtf(latin1(String.raw`{\rtf1\ansi Words\par}`)), appointment: { location: 'Room 9' } }), 'msg')
    const events: any[] = []
    const engine = new Engine((event, data) => event === 'docx:blocks' && events.push(...(data as Block[])))
    await engine.open(docx, { name: 'x.docx' })
    await engine.call('docx.start', [])
    expect(allText(events)).toContain('Where | Room 9')
  })
})

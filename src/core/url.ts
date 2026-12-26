/** Link schemes a document may open; any other (javascript:, data:, vbscript:, file:…) is shown as plain text. */
const SAFE_SCHEMES = new Set(['http', 'https', 'mailto', 'tel', 'sms', 'ftp', 'ftps'])

/** an address as a browser reads it, with the scheme it has (lower-cased; none: a relative address) */
function readUrl(href: string): { url: string; scheme: string | undefined } {
  // A target read from HTML by a reader that knows the XML entities only may still hold others ("javascript&colon;…",
  // "&NewLine;javascript:…"), which whatever reads the link next (a Markdown renderer) turns into their characters.
  const plain = href.replace(/&(colon|newline|tab|#x[0-9a-f]+|#\d+);?/gi, (m, e: string) => {
    const k = e.toLowerCase()
    if (k === 'colon') return ':'
    if (k === 'newline') return '\n'
    if (k === 'tab') return '\t'
    const code = k[1] === 'x' ? parseInt(k.slice(2), 16) : parseInt(k.slice(1), 10)
    return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : m
  })
  // browsers drop leading / trailing controls and spaces, and tabs / newlines anywhere: "java\tscript:" is a script link
  const url = plain.replace(/^[\u0000- ]+|[\u0000- ]+$/g, '').replace(/[\t\n\r]/g, '')
  const scheme = /^([a-z][a-z0-9+.-]*):/i.exec(url)?.[1].toLowerCase()
  return { url, scheme }
}

/**
 * A document's link target as it may be kept in a document or in a Markdown / HTML source, or undefined when following
 * it could run code: web, mail, phone and FTP links, and relative or in-document (`#bookmark`) targets are kept. What a
 * view may follow is narrower: `openHref`, `anchorName`.
 */
export function safeHref(href: string | null | undefined): string | undefined {
  if (!href) return undefined
  const { scheme } = readUrl(href)
  return !scheme || SAFE_SCHEMES.has(scheme) ? href : undefined
}

/** an address as a browser takes it: without the spaces and controls around it and the tabs and line breaks in it */
function stripped(s: string): string {
  let from = 0
  let to = s.length
  while (from < to && s.charCodeAt(from) <= 32) from++
  while (to > from && s.charCodeAt(to - 1) <= 32) to--
  return s.slice(from, to).replace(/[\t\n\r]/g, '')
}

/**
 * The address a link of a file opens, or undefined: only an absolute one with a safe scheme. A relative one (`/path`,
 * `page.html`, `?q`, `//host`, `#/route`) would be read against the address of the application the viewer runs in,
 * which is not where the file came from.
 *
 * It is read as the browser will read it: nothing decoded. A target that has its scheme only once an entity is decoded
 * (`mailto&colon;/../x`) is a relative path to the browser that gets it, whatever `safeHref` makes of it; that one is
 * asked too, for what reads the link after the viewer. What is given back is the address as the browser takes it,
 * so that what follows can tell its scheme from its start.
 */
export function openHref(href: string | null | undefined): string | undefined {
  if (!href || !safeHref(href)) return undefined
  const url = stripped(href)
  const scheme = /^([a-z][a-z0-9+.-]*):/i.exec(url)?.[1].toLowerCase()
  if (!scheme || !SAFE_SCHEMES.has(scheme)) return undefined
  // "https:path", of the page's own scheme, is relative to a browser too: a web address names its host after "//"
  return /^(?:https?|ftps?)$/.test(scheme) && !/^[a-z]+:[\\/]{2}/i.test(url) ? undefined : url
}

/**
 * The place in the same document a target names (`#bookmark`), or undefined. The viewer goes there itself: such a
 * target is never given to the browser, which would change the address of the host page. A route (`#/…`, `#!…`) is not
 * a place in a document.
 */
export function anchorName(href: string | null | undefined): string | undefined {
  return href ? /^#([^!/?&=][^/?&=]*)$/.exec(href)?.[1] : undefined
}

/** a web or mail address written in a text: where it is (`start` ≤ i < `end`), and the link it makes */
export interface TextLink {
  start: number
  end: number
  href: string
}

/** what may be an address: a scheme, a www. host, an e-mail address; what ends it is checked after (`trimLink`) */
const LINKISH = /\b(?:(?:https?|ftps?):\/\/[^\s<>"]+|www\.[^\s<>"]+|mailto:[^\s<>"]+|[\p{L}\p{N}._%+-]+@[\p{L}\p{N}-]+(?:\.[\p{L}\p{N}-]+)*\.\p{L}{2,}\b)/giu
/** the parts of an address a sentence puts after it: a stop, a comma, quotes */
const TRAILING = /[.,;:!?'"*_~]$/

const count = (s: string, ch: string) => s.split(ch).length - 1

/** an address without what the sentence around it put at its end: a stop, a bracket it opened before it */
function trimLink(s: string): string {
  for (;;) {
    const last = s[s.length - 1]
    if (TRAILING.test(last)) s = s.slice(0, -1)
    else if (last === ')' && count(s, ')') > count(s, '(')) s = s.slice(0, -1)
    else if (last === ']' && count(s, ']') > count(s, '[')) s = s.slice(0, -1)
    else if (last === '}' && count(s, '}') > count(s, '{')) s = s.slice(0, -1)
    else return s
  }
}

/**
 * The web and mail addresses a text holds, as a reader takes them: `https://…`, `ftp://…`, `www.…` (a web link),
 * `mailto:…` and `name@host.tld` (a mail link). What a sentence puts after one (a stop, a closing bracket it did not
 * open) is not part of it. At most `max` of them.
 */
export function findLinks(text: string, max = 20): TextLink[] {
  // (most texts have none: the look for them is skipped)
  if (!text || (text.indexOf(':') < 0 && text.indexOf('@') < 0 && !/www\./i.test(text))) return []
  const out: TextLink[] = []
  LINKISH.lastIndex = 0
  for (let m = LINKISH.exec(text); m && out.length < max; m = LINKISH.exec(text)) {
    const s = trimLink(m[0])
    const low = s.toLowerCase()
    let href: string
    if (/^(?:https?|ftps?):\/\//.test(low)) {
      // a host after the scheme
      if (!/^[a-z]+:\/\/[^/?#\s]/.test(low)) continue
      href = s
    } else if (low.startsWith('www.')) {
      // a host of two names at least after www.
      if (!/^www\.[^./?#\s]+\.[^./?#\s]/.test(low)) continue
      href = 'https://' + s
    } else if (low.startsWith('mailto:')) {
      if (s.length < 8) continue
      href = s
    } else href = 'mailto:' + s
    out.push({ start: m.index, end: m.index + s.length, href })
  }
  return out
}

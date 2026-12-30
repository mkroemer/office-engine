import { describe, expect, test } from 'bun:test'
import { declaredEncoding, encoderOf, matchItems, readText, writeText } from '../src/core/textfile'
import { Engine } from '../src/core/worker/engine'
import type { TextFile } from '../src/core/worker/protocol'

const utf8 = (s: string) => new TextEncoder().encode(s)
const latin = (s: string) => Uint8Array.from(s, (c) => c.charCodeAt(0))
const bytes = (...parts: (Uint8Array | number[] | string)[]) => Uint8Array.from(parts.flatMap((p) => [...(typeof p === 'string' ? latin(p) : p)]))
const hex = (b: Uint8Array) => Buffer.from(b).toString('hex')

/** reads a file and writes it back with its text changed by `change` */
function save(file: Uint8Array, change: (text: string) => string = (t) => t, html = false, type?: string) {
  const { text, form } = readText(file, type, undefined, undefined, html)
  return { text, form, ...writeText(file, form, change(text)) }
}

describe('what was not edited is saved byte for byte, what was edited as the file is written', () => {
  const hash = (t: string) => '#' + t
  test('UTF-8 with a byte order mark and CRLF', () => {
    const file = bytes([0xef, 0xbb, 0xbf], 'x=1\r\ny=2\r\n')
    expect(hex(save(file).bytes)).toBe(hex(file))
    expect(hex(save(file, hash).bytes)).toBe(hex(bytes([0xef, 0xbb, 0xbf], '#x=1\r\ny=2\r\n')))
  })

  test('UTF-16 with a byte order mark, both orders', () => {
    for (const [encoding, mark] of [['utf-16le', [0xff, 0xfe]], ['utf-16be', [0xfe, 0xff]]] as const) {
      const file = bytes([...mark], encoderOf(encoding)!('x=1\r\né 😀\r\n')!)
      expect(save(file).form).toEqual({ encoding, bom: true, html: false })
      expect(hex(save(file).bytes)).toBe(hex(file))
      expect(hex(save(file, hash).bytes)).toBe(hex(bytes([...mark], encoderOf(encoding)!('#x=1\r\né 😀\r\n')!)))
    }
  })

  test('UTF-16 without a mark, as the transport or the host names it', () => {
    const file = encoderOf('utf-16le')!('a\nb\n')!
    const { form } = readText(file, 'text/plain; charset=utf-16le')
    expect(form).toEqual({ encoding: 'utf-16le', bom: false, html: false, told: true })
    expect(hex(writeText(file, form, 'a\nc\n').bytes)).toBe(hex(encoderOf('utf-16le')!('a\nc\n')!))
  })

  test('Windows-1252', () => {
    const file = bytes('name=caf', [0xe9], '\n')
    const saved = save(file, hash)
    expect(saved.encoding).toBe('windows-1252')
    expect(hex(saved.bytes)).toBe(hex(bytes('#name=caf', [0xe9], '\n')))
  })

  test('mixed line ends, each kept, also by an edited line; a new line takes the usual one', () => {
    const file = latin('a\r\nb\nc\r\n')
    // (a textarea gives its text in LF)
    const lf = (t: string) => t.replace(/\r\n?/g, '\n')
    expect(hex(save(file, lf).bytes)).toBe(hex(file))
    expect(hex(save(file, (t) => hash(lf(t))).bytes)).toBe(hex(latin('#a\r\nb\nc\r\n')))
    expect(hex(save(file, () => 'a\nB\nc\n').bytes)).toBe(hex(latin('a\r\nB\nc\r\n')))
    expect(hex(save(file, () => 'a\nnew\nb\nc\n').bytes)).toBe(hex(latin('a\r\nnew\r\nb\nc\r\n')))
  })

  test('CR line ends', () => {
    const file = latin('a\rb\r')
    expect(hex(save(file, () => '#a\nb\n').bytes)).toBe(hex(latin('#a\rb\r')))
  })

  test('an empty line after a CR is not swallowed by an LF', () => {
    expect(hex(save(latin('a\rb\n\nc\n'), () => 'a\n\nc\n').bytes)).toBe(hex(latin('a\r\rc\n')))
    expect(hex(save(latin('a\rz\nz\nz\n'), () => 'a\n\nz\nz\nz\n').bytes)).toBe(hex(latin('a\r\rz\nz\nz\n')))
  })

  test('a missing last line break stays missing, and one typed or deleted is written', () => {
    const file = latin('a\r\nb')
    expect(hex(save(file, () => 'A\nb').bytes)).toBe(hex(latin('A\r\nb')))
    expect(hex(save(file, () => 'a\nb\nc').bytes)).toBe(hex(latin('a\r\nb\r\nc')))
    expect(hex(save(file, () => 'a\nb\n').bytes)).toBe(hex(latin('a\r\nb\r\n')))
    expect(hex(save(latin('a\r\nb\r\n'), () => 'a\nb').bytes)).toBe(hex(latin('a\r\nb')))
    expect(save(latin(''), () => 'x').bytes).toEqual(latin('x'))
    expect(save(bytes([0xef, 0xbb, 0xbf]), () => '').bytes).toEqual(bytes([0xef, 0xbb, 0xbf]))
  })

  test('bytes that are no UTF-8 in a UTF-8 file stay, also on an edited line', () => {
    const file = bytes(utf8('Đà Nẵng, Huế, Hội An\n'), 'bad ', [0xe9], ' here, old\n')
    const saved = save(file, (t) => t.replace('old', 'new'))
    expect(hex(saved.bytes)).toBe(hex(bytes(utf8('Đà Nẵng, Huế, Hội An\n'), 'bad ', [0xe9], ' here, new\n')))
    expect(saved.unfit).toBeUndefined()
  })

  test('an edited line keeps the bytes of the words that were not edited', () => {
    // Shift_JIS has two byte sequences for ∵; the file's own (not the one that would be written) stays
    const file = bytes([0x87, 0x9a], ' old ', [0x93, 0xfa], '\n')
    const form = { encoding: 'shift_jis', bom: false, html: false }
    expect(readText(file, 'text/plain;charset=shift_jis').text).toBe('∵ old 日\n')
    expect(hex(writeText(file, form, '∵ new 日\n').bytes)).toBe(hex(bytes([0x87, 0x9a], ' new ', [0x93, 0xfa], '\n')))
    // typed: the one the WHATWG encoder writes
    expect(hex(encoderOf('shift_jis')!('∵')!)).toBe('81e6')
  })

  test('Windows-1258: a letter and its tone mark are written apart again', () => {
    // "Tiếng Việt" as Windows writes it: ê, then the mark
    const file = bytes('Ti', [0xea, 0xec], 'ng Vi', [0xea, 0xf2], 't, H', [0xe0], '\r\n')
    const { text, form } = readText(file, 'text/plain;charset=windows-1258')
    expect(text).toBe('Tiếng Việt, Hà\r\n')
    expect(hex(writeText(file, form, text).bytes)).toBe(hex(file))
    const saved = writeText(file, form, 'Tiếng Việt, Hà\nĐường Nguyễn Huệ'.normalize('NFD'))
    expect(saved.unfit).toBeUndefined()
    expect(new TextDecoder('windows-1258').decode(saved.bytes).normalize('NFC')).toBe('Tiếng Việt, Hà\r\nĐường Nguyễn Huệ')
  })

  test('a character the encoding cannot hold: the whole file as UTF-8, each line ending as it did', () => {
    const file = bytes('caf', [0xe9], '\r\nb\nc')
    const saved = save(file, (t) => t.replace('b', '漢'))
    expect(saved.unfit).toBe('windows-1252')
    expect(saved.encoding).toBe('utf-8')
    // (no byte order mark is added)
    expect(hex(saved.bytes)).toBe(hex(utf8('café\r\n漢\nc')))
    // the next save, without it, is in the file's own encoding again
    expect(hex(writeText(file, saved.form, saved.text).bytes)).toBe(hex(file))
  })

  test('ISO-2022-JP is not written: the file as it is while its text is, else UTF-8', () => {
    const file = bytes('<meta charset="iso-2022-jp">\n', [0x1b], '$BF|K\\', [0x1b], '(B\n')
    const saved = save(file, (t) => t, true)
    expect(saved.text).toContain('日本')
    expect(hex(saved.bytes)).toBe(hex(file))
    const edited = save(file, (t) => t + 'x\n', true)
    expect(edited.unfit).toBe('iso-2022-jp')
    expect(new TextDecoder().decode(edited.bytes)).toBe('<meta charset="utf-8">\n日本\nx\n')
  })
})

describe('the encoding a file declares', () => {
  const page = (charset: string, body: Uint8Array | number[]) => bytes(`<!doctype html>\n<meta charset="${charset}">\n<p>`, body, '</p>\n')
  const httpEquiv = (charset: string, body: number[]) => bytes(`<meta http-equiv="Content-Type" content="text/html; charset=${charset}">\n<p>`, body, '</p>\n')

  test('is what the file is read in', () => {
    const cases: [Uint8Array, string][] = [
      [page('windows-1251', [0xcf, 0xf0, 0xe8, 0xe2, 0xe5, 0xf2]), 'Привет'],
      [httpEquiv('Shift_JIS', [0x93, 0xfa, 0x96, 0x7b]), '日本'],
      [page('iso-8859-2', [0x5a, 0x61, 0xbf, 0xf3, 0xb3, 0xe6]), 'Zażółć'],
      [bytes('<?xml version="1.0" encoding="windows-1251"?>\n<svg><text>', [0xcf], '</text></svg>\n'), 'П'],
    ]
    for (const [file, word] of cases) {
      const read = readText(file, undefined, undefined, undefined, true)
      expect(read.text).toContain(word)
      expect(hex(writeText(file, read.form, read.text).bytes)).toBe(hex(file))
    }
  })

  test('only where a browser would find it', () => {
    const found = (s: string) => declaredEncoding(s, true)?.encoding
    expect(found('<!-- <meta charset=koi8-r> --><meta charset=ibm866>')).toBe('ibm866')
    expect(found('<script>s = \'<meta charset="koi8-r">\'</script><meta charset=ibm866>')).toBe('ibm866')
    expect(found('<div title="<meta charset=koi8-r>"><meta charset = \'ibm866\' >')).toBe('ibm866')
    expect(found('<meta charset=no-such-set><meta charset=ibm866>')).toBe('ibm866')
    expect(found('<meta name="x" content="charset=koi8-r">')).toBeUndefined()
    expect(found(' '.repeat(1100) + '<meta charset=koi8-r>')).toBeUndefined()
    expect(found('<meta charset=')).toBeUndefined()
    // no web page: only an XML declaration counts
    expect(declaredEncoding('<meta charset=koi8-r>', false)).toBeNull()
    expect(declaredEncoding('# a\n<?xml version="1.0" encoding="koi8-r"?>', false)).toBeNull()
  })

  test('after the byte order mark and the transport’s charset', () => {
    const file = page('windows-1251', [0xe9])
    expect(readText(file, 'text/html; charset=windows-1252', undefined, undefined, true).text).toContain('é')
    expect(readText(bytes([0xef, 0xbb, 0xbf], page('windows-1251', utf8('é'))), undefined, undefined, undefined, true).text).toContain('é')
  })

  test('a declaration the bytes contradict', () => {
    const read = (file: Uint8Array) => readText(file, undefined, undefined, undefined, true)
    // UTF-8 under another name: UTF-8 (a browser shows mojibake; an edit must not mix two encodings)
    for (const label of ['iso-8859-1', 'windows-1251', 'shift_jis']) expect(read(page(label, utf8('Café'))).form.encoding).toBe('utf-8')
    // another encoding under the name of UTF-8: guessed, as without a declaration
    expect(read(page('utf-8', [0x93, 0xc9, 0x94])).form.encoding).toBe('windows-1252')
    // (ASCII alone: the name is taken, and what is typed is written in it)
    const file = page('windows-1251', latin('a'))
    expect(save(file, (t) => t.replace('>a<', '>я<'), true).bytes).toEqual(page('windows-1251', [0xff]))
    // a declared UTF-16 that was read as ASCII is none
    expect(read(page('utf-16', utf8('é'))).form.encoding).toBe('utf-8')
  })

  test('UTF-8 is written with it: the declaration names UTF-8 then, and nothing else of the file changes', () => {
    const file = bytes('<meta charset=windows-1252>\r\n<p>Caf', [0xe9], '</p>\r\n<p>Edit me</p>\r\n')
    const saved = save(file, (t) => t.replace('Edit me', 'Edit me ✓'), true)
    expect(saved.unfit).toBe('windows-1252')
    expect(new TextDecoder().decode(saved.bytes)).toBe('<meta charset=utf-8>\r\n<p>Café</p>\r\n<p>Edit me ✓</p>\r\n')
    const xml = bytes('<?xml version="1.0" encoding="iso-8859-1"?>\n<svg/>\n')
    expect(new TextDecoder().decode(save(xml, (t) => t.replace('<svg/>', '<svg>✓</svg>')).bytes)).toBe('<?xml version="1.0" encoding="utf-8"?>\n<svg>✓</svg>\n')
  })

  test('a declaration that was edited is followed', () => {
    const file = page('windows-1252', [0xe9])
    const to = save(file, (t) => t.replace('windows-1252', 'utf-8'), true)
    expect(new TextDecoder().decode(to.bytes)).toBe('<!doctype html>\n<meta charset="utf-8">\n<p>é</p>\n')
    expect(to.unfit).toBeUndefined()
    const back = save(to.bytes, (t) => t.replace('utf-8', 'windows-1251').replace('é', 'П'), true)
    expect(hex(back.bytes)).toBe(hex(page('windows-1251', [0xcf])))
    // one that cannot hold the text
    expect(save(file, (t) => t.replace('windows-1252', 'windows-1251'), true).unfit).toBe('windows-1251')
    // XML may name UTF-16
    const xml = latin('<?xml version="1.0" encoding="utf-8"?>\n<a/>\n')
    const wide = save(xml, (t) => t.replace('utf-8', 'utf-16'))
    expect([...wide.bytes.subarray(0, 4)]).toEqual([0xff, 0xfe, 0x3c, 0])
  })
})

const DOUBLE = ['gbk', 'gb18030', 'big5', 'euc-jp', 'euc-kr', 'shift_jis']
const SINGLE = [
  'ibm866', 'iso-8859-2', 'iso-8859-3', 'iso-8859-4', 'iso-8859-5', 'iso-8859-6', 'iso-8859-7', 'iso-8859-8', 'iso-8859-8-i', 'iso-8859-10',
  'iso-8859-13', 'iso-8859-14', 'iso-8859-15', 'iso-8859-16', 'koi8-r', 'koi8-u', 'macintosh', 'windows-874', 'windows-1250', 'windows-1251',
  'windows-1252', 'windows-1253', 'windows-1254', 'windows-1255', 'windows-1256', 'windows-1257', 'windows-1258', 'x-mac-cyrillic', 'x-user-defined',
]

/** every byte sequence of an encoding that reads as text */
function* everything(encoding: string): Generator<number[]> {
  for (let a = 0; a < 256; a++) yield [a]
  if (!DOUBLE.includes(encoding)) return
  for (let a = 0x81; a <= 0xfe; a++) for (let b = 0; b <= 0xff; b++) yield [a, b]
  if (encoding === 'euc-jp') for (let a = 0xa1; a <= 0xfe; a++) for (let b = 0xa1; b <= 0xfe; b++) yield [0x8f, a, b]
  if (encoding === 'gb18030') for (let a = 0x81; a <= 0x84; a++) for (let b = 0x30; b <= 0x39; b++) for (let c = 0x81; c <= 0xfe; c++) for (let d = 0x30; d <= 0x39; d++) yield [a, b, c, d]
}

describe('legacy encoders', () => {
  test.each([...SINGLE, ...DOUBLE])('%s: all that is read is written as bytes that read the same', (encoding) => {
    const read = new TextDecoder(encoding, { fatal: true, ignoreBOM: true })
    const encode = encoderOf(encoding)!
    let n = 0
    const wrong: string[] = []
    for (const s of everything(encoding)) {
      let text: string
      try {
        text = read.decode(Uint8Array.from(s))
      } catch {
        continue
      }
      // (two characters that are not one in the encoding: a byte that is nothing, then one of ASCII)
      // (U+FFFD, which GB 18030 can also spell out, is not written: it stands for bytes that could not be read)
      if (!text || text.includes('\uFFFD')) continue
      const want = encoding === 'windows-1258' ? text.normalize('NFC') : text
      const written = encode(want)
      n++
      const again = written && read.decode(written)
      if (again === null || (encoding === 'windows-1258' ? again.normalize('NFC') : again) !== want) wrong.push(`${hex(Uint8Array.from(s))} ${want.codePointAt(0)!.toString(16)}`)
    }
    expect(wrong.slice(0, 10)).toEqual([])
    expect(n).toBeGreaterThan(DOUBLE.includes(encoding) ? 7000 : 150)
  })

  test('what the WHATWG encoder writes where several bytes give one character', () => {
    const of = (encoding: string, c: string) => hex(encoderOf(encoding)!(c)!)
    expect(of('shift_jis', '≒')).toBe('81e0')
    expect(of('shift_jis', 'ⅰ')).toBe('fa40')
    expect(of('big5', '十')).toBe('a451')
    expect(of('big5', '═')).toBe('f9f9')
    expect(of('gbk', '€')).toBe('80')
    expect(of('gb18030', '€')).toBe('a2e3')
    expect(of('gb18030', '😀')).toBe('9439fc36')
    // GBK has no four-byte characters
    expect(encoderOf('gbk')!('😀')).toBeNull()
    expect(encoderOf('windows-1252')!('漢')).toBeNull()
  })
})

/** a small repeatable random */
function random(seed: number) {
  return (n: number) => {
    seed = (seed * 48271) % 2147483647
    return seed % n
  }
}

test('random files and edits: every line that was not edited keeps its bytes', () => {
  const words: Record<string, string[]> = {
    'utf-8': ['a', 'né', '漢', '😀', '"', ' ', '<p>', ''],
    'utf-16le': ['a', 'né', '漢', '😀', ' ', '\u0a0d', '\u000a0'],
    'utf-16be': ['a', 'né', '漢', '😀', ' ', '\u0a0d'],
    'windows-1252': ['a', 'né', '€', ' ', ';', ''],
    'windows-1251': ['a', 'Привет', ' ', ',', ''],
    'windows-1258': ['a', 'Việt', 'Đường', ' ', ',', ''],
    shift_jis: ['a', '日本', 'ｱ', ' ', '∵', ''],
    big5: ['a', '中文', '十', ' ', ''],
    gb18030: ['a', '汉字', '😀', ' ', '7', ''],
    'euc-kr': ['a', '한글', ' ', '.', ''],
    'euc-jp': ['a', '日本', 'ｱ', ' ', ''],
  }
  for (const [encoding, list] of Object.entries(words)) {
    for (let seed = 1; seed <= 150; seed++) {
      const r = random(seed * 7 + encoding.length)
      const word = () => list[r(list.length)]
      const line = () => Array.from({ length: r(6) }, word).join('').replace(/000a|\n/g, '')
      const eol = () => ['\n', '\r\n', '\r'][r(3)]
      // lines with a number of their own, so that which is which can be said, and some that repeat
      const lines = Array.from({ length: 1 + r(30) }, (_, k) => ({ text: r(4) ? `${k}:${line()}` : line(), eol: eol() }))
      if (r(3) === 0) lines[lines.length - 1].eol = ''
      const bom = encoding.startsWith('utf') && (encoding !== 'utf-8' || r(2) === 0)
      const enc = (s: string) => [...encoderOf(encoding)!(s)!]
      const mark = bom ? (encoding === 'utf-8' ? [0xef, 0xbb, 0xbf] : encoding === 'utf-16le' ? [0xff, 0xfe] : [0xfe, 0xff]) : []
      // (a CR line break before an empty line ending in LF reads as one CRLF)
      for (let k = 1; k < lines.length; k++) if (lines[k - 1].eol === '\r' && !lines[k].text && lines[k].eol === '\n') lines[k].eol = '\r'
      if (lines.at(-1)!.eol === '' && !lines.at(-1)!.text) lines.pop()
      const file = Uint8Array.from([...mark, ...lines.flatMap((l) => enc(l.text + l.eol))])
      const form = { encoding, bom, html: false }
      const text = lines.map((l) => l.text + l.eol).join('')
      expect(hex(writeText(file, form, text).bytes)).toBe(hex(file))

      // edit: change, delete or add some lines; the text comes back in LF, as from a textarea
      type Edited = { text: string; old?: { text: string; eol: string } }
      const next: Edited[] = []
      lines.forEach((l, k) => {
        const what = r(8)
        if (what === 0) return
        if (what === 1) next.push({ text: `new ${k} ${line()}` })
        next.push(what === 2 ? { text: `changed ${k} ${line()}` } : { text: l.text, old: l })
      })
      const ended = !lines.length || lines.at(-1)!.eol !== ''
      const now = next.map((l) => l.text).join('\n') + (ended && next.length ? '\n' : '')
      if (!ended && next.length && !next.at(-1)!.text) continue
      const saved = writeText(file, form, now)
      expect(saved.unfit).toBeUndefined()
      const read = readText(saved.bytes, undefined, encoding).text
      expect(read.replace(/\r\n?/g, '\n')).toBe(now)
      expect([...saved.bytes.subarray(0, mark.length)]).toEqual(mark)
      // a kept line with a number of its own has its own break
      for (const [k, l] of next.entries()) {
        if (!l.old || !/^\d+:/.test(l.text) || !l.old.eol || k === next.length - 1) continue
        expect(hex(saved.bytes)).toContain(hex(Uint8Array.from(enc(l.old.text + l.old.eol))))
      }
    }
  }
})

test('matchItems pairs what is the same, in order', () => {
  const r = random(5)
  for (let round = 0; round < 500; round++) {
    const a = Array.from({ length: r(40) }, () => 'abcde'[r(round % 2 ? 2 : 5)])
    const b = a.flatMap((x) => (r(5) === 0 ? [] : r(6) === 0 ? ['n', x] : [x]))
    const match = matchItems(a, b)
    let last = -1
    match.forEach((i, j) => {
      if (i < 0) return
      expect(i).toBeGreaterThan(last)
      expect(a[i]).toBe(b[j])
      last = i
    })
    // (no item of `b` but the new ones is left out, when few were taken away)
    if (round % 2 === 0) expect(match.filter((i) => i >= 0).length).toBeGreaterThanOrEqual(b.length / 3)
  }
})

test('matchItems past a thousand differences, the sides of unequal length', () => {
  const r = random(11)
  for (const [n, m, k] of [[10_000, 10_000, 3], [1500, 30_000, 2], [30_000, 1500, 2], [800, 801, 40], [1, 5000, 1]]) {
    const a = Array.from({ length: n }, () => `${r(k)}`)
    const b = Array.from({ length: m }, () => `${r(k)}`)
    let last = -1
    let kept = 0
    matchItems(a, b).forEach((i, j) => {
      if (i < 0) return
      expect(i > last && a[i] === b[j]).toBe(true)
      last = i
      kept++
    })
    // (the longest there is of random sequences over 40 values is about a quarter of them)
    expect(kept).toBeGreaterThan(Math.min(n, m) / 5)
  }
})

test('the time grows with the file, not with its square', () => {
  const time = (n: number, make: (n: number) => [string, string]) => {
    const [before, after] = make(n)
    const file = utf8(before)
    const form = { encoding: 'utf-8', bom: false, html: false }
    let best = Infinity
    for (let k = 0; k < 3; k++) {
      const t = performance.now()
      writeText(file, form, after)
      best = Math.min(best, performance.now() - t)
    }
    return best
  }
  const cases: Record<string, (n: number) => [string, string]> = {
    'two edits far apart': (n) => {
      const lines = Array.from({ length: n }, (_, k) => `const x${k} = ${k}`)
      const edited = [...lines]
      edited[0] = 'a'
      edited[n - 1] = 'b'
      return [lines.join('\n'), edited.join('\n')]
    },
    'every line changed': (n) => [Array.from({ length: n }, (_, k) => `a ${k}`).join('\n'), Array.from({ length: n }, (_, k) => `  a ${k}`).join('\n')],
    'every line the same': (n) => ['x\n'.repeat(n), 'y\n' + 'x\n'.repeat(n - 2) + 'y\n'],
    'one line': (n) => {
      const line = Array.from({ length: n }, (_, k) => `v${k}=1;`).join('')
      return [line, line.replace('v7=1', 'v7=2') + 'w']
    },
  }
  for (const [name, make] of Object.entries(cases)) {
    const small = time(25_000, make)
    const large = time(200_000, make)
    console.log(`${name}: ${small.toFixed(0)} ms for 25,000, ${large.toFixed(0)} ms for 200,000`)
    expect(large).toBeLessThan(Math.max(small, 5) * 32)
  }
}, 60_000)

describe('the engine', () => {
  const open = async (file: Uint8Array, name: string, type = '', language?: string) => {
    const engine = new Engine(() => {})
    await engine.call('open', [new Blob([file as BlobPart], { type }), { name, language }])
    return { source: (await engine.call('plain.source', [])) as string, file: (await engine.call('plain.file', [])) as TextFile | null }
  }

  test('keeps the file and its form for a text that is saved', async () => {
    const page = bytes('<meta charset=windows-1251>\n<p>', [0xcf], '</p>\n')
    const { source, file } = await open(page, 'a.html')
    expect(source).toContain('П')
    expect(file!.form).toEqual({ encoding: 'windows-1251', bom: false, html: true })
    expect(new Uint8Array(await file!.bytes.arrayBuffer())).toEqual(page)
    expect((await open(latin('a,b\n1,2\n'), 'a.csv')).file).toBeNull()
  })

  test('a web page shown as its code is read by what it declares too', async () => {
    const page = bytes('<meta charset=windows-1251>\n<p>', [0xcf], '</p>\n')
    for (const [name, language] of [['a.html', 'html'], ['a.txt', 'html'], ['a.html', 'jinja']]) {
      const { source, file } = await open(page, name, '', language)
      expect(source).toContain('П')
      expect(file!.form).toEqual({ encoding: 'windows-1251', bom: false, html: true })
    }
    // (in a script it is a string)
    expect((await open(page, 'a.js', '', 'javascript')).file!.form).toEqual({ encoding: 'windows-1252', bom: false, html: false })
  })

  test('the HTML taken out of an MHTML file says it is UTF-8, which it is saved in', async () => {
    const mht = latin('MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary=b\r\n\r\n--b\r\nContent-Type: text/html; charset=windows-1252\r\nContent-Transfer-Encoding: quoted-printable\r\n\r\n<meta charset=3Dwindows-1252><p>Caf=E9</p>\r\n--b--\r\n')
    const { source, file } = await open(mht, 'a.html')
    expect(source).toContain('<meta charset=utf-8><p>Café</p>')
    expect(file!.form.encoding).toBe('utf-8')
    expect(new TextDecoder().decode(await file!.bytes.arrayBuffer())).toBe(source)
  })
})

describe('what is written reads as the text', () => {
  const read = (b: Uint8Array, encoding: string) => readText(b, undefined, encoding).text

  test('UTF-16 of an odd length: what is typed after the stray byte is not garbled', () => {
    const file = bytes([0xff, 0xfe, 0x61, 0, 0x0a, 0, 0x62])
    const saved = save(file, (t) => t + '\nmore text\n')
    expect(saved.encoding).toBe('utf-16le')
    expect(read(saved.bytes, 'utf-16le')).toBe('a\n\uFFFD\nmore text\n')
    // (unedited, the stray byte stays)
    expect(hex(save(file).bytes)).toBe(hex(file))
  })

  test('a GB 18030 line ending in a cut-off sequence, now the last of the file', () => {
    const file = bytes('<?xml version="1.0" encoding="gb18030"?>\nx', [0xcc, 0x31, 0x88], '\nz\n')
    const before = readText(file).text
    const want = before.replace('\nz\n', '')
    const saved = save(file, () => want)
    // (the bytes would read as one U+FFFD there, without the "1": written afresh, which GB 18030 cannot: UTF-8)
    expect(saved.unfit).toBe('gb18030')
    expect(new TextDecoder().decode(saved.bytes)).toBe(want.replace('gb18030', 'utf-8'))
  })

  test('pieces that are spliced and would read as something else are written afresh', () => {
    // the line cut in a sequence in mid-file, with no line break after it any more
    const file = bytes('a ', [0x81, 0x30, 0x81], '\nb\nc\n')
    const form = { encoding: 'gb18030', bom: false, html: false }
    const before = read(file, 'gb18030')
    const want = before.slice(0, before.indexOf('\nb'))
    const saved = writeText(file, form, want)
    expect(new TextDecoder(saved.encoding).decode(saved.bytes)).toBe(want)
  })
})

describe('every declaration counts, and an edited file says what it is in', () => {
  const xhtml = (xml: string, meta: string, body: number[] | Uint8Array) => bytes(`<?xml version="1.0" encoding="${xml}"?>\n<html><head><meta charset="${meta}"/></head><body>`, body, '</body></html>\n')
  const text = (b: Uint8Array) => new TextDecoder().decode(b)

  test('UTF-8 for a character renames all of them', () => {
    const saved = save(xhtml('windows-1252', 'windows-1252', [0x63, 0x61, 0x66, 0xe9]), (t) => t.replace('</body>', '✓</body>'), true)
    expect(text(saved.bytes)).toBe(text(xhtml('utf-8', 'utf-8', utf8('café✓'))))
  })

  test('one of them edited wins', () => {
    const file = xhtml('windows-1252', 'windows-1252', [0xe9])
    for (const edit of ['encoding="windows-1252"', 'charset="windows-1252"']) {
      const saved = save(file, (t) => t.replace(edit, edit.replace('windows-1252', 'koi8-r')).replace('é', 'П'), true)
      expect(hex(saved.bytes)).toBe(hex(xhtml('koi8-r', 'koi8-r', [0xf0])))
    }
  })

  test('declared UTF-8 over bytes that are not: all of it UTF-8 once edited', () => {
    const file = bytes('<meta charset="utf-8">\n<p>caf', [0xe9], '</p>\n<p>x</p>\n')
    expect(hex(save(file, (t) => t, true).bytes)).toBe(hex(file))
    const saved = save(file, (t) => t.replace('<p>x', '<p>é'), true)
    expect(text(saved.bytes)).toBe('<meta charset="utf-8">\n<p>café</p>\n<p>é</p>\n')
    expect(saved.unfit).toBeUndefined()
    // (a transport that names the encoding was no guess)
    expect(save(file, (t) => t + 'é', true, 'text/html;charset=windows-1252').encoding).toBe('windows-1252')
  })

  test('UTF-8 under another name: renamed once edited', () => {
    const file = bytes('<meta charset="iso-8859-1">\r\n<p>', utf8('Café'), '</p>\r\n')
    expect(hex(save(file, (t) => t, true).bytes)).toBe(hex(file))
    const saved = save(file, (t) => t.replace('Caf', 'The caf'), true)
    expect(text(saved.bytes)).toBe('<meta charset="utf-8">\r\n<p>The café</p>\r\n')
    expect(saved.unfit).toBeUndefined()
  })

  test('a web page without a declaration that has to become UTF-8 gets a byte order mark; another file does not', () => {
    const file = bytes('<p>caf', [0xe9], '</p>\n')
    const page = save(file, (t) => t + '✓\n', true)
    expect(page.unfit).toBe('windows-1252')
    expect(hex(page.bytes)).toBe(hex(bytes([0xef, 0xbb, 0xbf], utf8('<p>café</p>\n✓\n'))))
    expect(save(file, (t) => t + '✓\n').bytes[0]).toBe(0x3c)
  })
})

describe('many differences among lines that repeat', () => {
  const mixed = Array.from({ length: 5000 }, (_, i) => (i % 2 ? 'a;\n' : 'a;\r\n')).join('')
  for (const [name, added] of [['lines the file has not', 'new'], ['lines the file has', 'a;']]) {
    test(`a line put in after every 4th (${name}): every line keeps its break`, () => {
      const saved = save(latin(mixed), (t) => t.split(/\r?\n/).flatMap((l, i) => (i % 4 === 0 && l ? [l, added] : [l])).join('\n'))
      const out = new TextDecoder().decode(saved.bytes)
      expect(out.split('\r\n').length - 1).toBeGreaterThanOrEqual(2500)
      expect(out.split(/(?<!\r)\n/).length - 1).toBeGreaterThanOrEqual(2500)
    })
  }
})

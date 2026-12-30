/** A web page saved as one file (MHTML, often named .doc): opened with its pictures, saved as an HTML file that has them. */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { PAGE_LIMITS, ZIP_LIMITS } from '../src/core/limits'
import { mhtmlToHtml } from '../src/core/mhtml'
import { bytesOf } from '../src/core/mail/mime'
import { Engine } from '../src/core/worker/engine'
import type { OpenParams } from '../src/core/worker/protocol'
import { DocumentClient } from '../src/core/worker/client'
import { startCollab } from '../src/collab'
import { docxHost } from '../src/collab/docx-host'
import { CollabHub } from '../src/collab/hub'
import { HTML_REV } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import { opInsert } from '../src/react/edit/input'

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAIAAAB7QOjdAAAADUlEQVR4nGP4zwAE/wEHAAH/4iOeWQAAAABJRU5ErkJggg=='
const GIF = 'R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7'
const DATA = `data:image/png;base64,${PNG}`
const DATA_GIF = `data:image/gif;base64,${GIF}`

interface PartOf {
  type: string
  at?: string
  cid?: string
  how?: string
  body: string
  more?: string
}
const part = (p: PartOf) =>
  [p.at !== undefined && `Content-Location: ${p.at}`, p.cid && `Content-ID: <${p.cid}>`, p.how && `Content-Transfer-Encoding: ${p.how}`, `Content-Type: ${p.type}`, p.more].filter(Boolean).join('\r\n') + `\r\n\r\n${p.body}\r\n`
const multipart = (parts: string[], boundary = 'b1', end = `--${boundary}--\r\n`) => parts.map((p) => `--${boundary}\r\n${p}`).join('') + end
const mht = (parts: string[], more = '') => `MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary="b1"${more}\r\n\r\n${multipart(parts)}`
const page = (body: string, at = 'file:///C:/a.htm', type = 'text/html; charset="utf-8"') => part({ type, at, body: `<html><body>${body}</body></html>` })
const png = (at: string | undefined, more: Partial<PartOf> = {}) => part({ type: 'image/png', at, how: 'base64', body: PNG, ...more })

/** the HTML of a file, and what was said of its pictures */
function html(file: string, opts: Parameters<typeof mhtmlToHtml>[1] = {}) {
  const said: string[] = []
  return { text: mhtmlToHtml(bytesOf(file), { warn: (t) => said.push(t), ...opts }), said }
}
/** `ref` in the page, of a picture at `at`: as it is written, its quotes off */
const written = (ref: string, at: string, from = 'file:///C:/a.htm') => /src="([^"]*)"/.exec(html(mht([page(`<img src="${ref}">`, from), png(at)])).text)![1]

async function open(file: string | Uint8Array, name = 'page.doc', params: OpenParams = {}) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info = await engine.open(typeof file === 'string' ? bytesOf(file) : file, { name, ...params })
  if (info.kind === 'docx') await engine.call('docx.start', [])
  const paras: Paragraph[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  const saved = (await engine.call('plain.file', [])) as { bytes: Blob } | null
  return { engine, info, paras, warnings: events.filter((e) => e.event === 'warning').map((e) => e.data.text as string), source: (await engine.call('plain.source', [])) as string, saved: saved && (await saved.bytes.text()) }
}

const REPORT = mht([page('<p>Weekly report</p><p>Chart: <img src="a_files/image001.png" width=300 height=150></p>'), png('file:///C:/a_files/image001.png')])

describe('the pictures of an MHTML page', () => {
  test('are on the page and in the file that is saved, unedited too', async () => {
    const { info, paras, saved, source, warnings } = await open(REPORT)
    expect(info).toMatchObject({ kind: 'docx', imported: 'html' })
    expect(paras.map((p) => p.runs.map((r) => (r.t === 'text' ? r.text : r.t)).join(''))).toEqual(['Weekly report', 'Chart: img'])
    expect(paras[1].runs.find((r) => r.t === 'img')).toMatchObject({ w: 225, h: 112.5 })
    expect(saved).toBe(`<html><body><p>Weekly report</p><p>Chart: <img src="${DATA}" width=300 height=150></p></body></html>`)
    expect(source).toBe(saved!)
    expect(warnings).toEqual([])
    // (saved and opened again: as any HTML file)
    const again = await open(new TextEncoder().encode(saved!), 'page.html')
    expect(again.paras[1].runs.some((r) => r.t === 'img')).toBe(true)
  })

  test('are found by any address that names them', () => {
    const at = 'file:///C:/a_files/image001.png'
    for (const ref of ['a_files/image001.png', './a_files/image001.png', 'a_files\\image001.png', 'A_Files/Image001.PNG', ' a_files/image001.png ', 'a_files/image001.png#x', 'file:///C:/a_files/image001.png', 'C:\\a_files\\image001.png', '/C:/a_files/image001.png'])
      expect([ref, written(ref, at)]).toEqual([ref, DATA])
    for (const [ref, loc, from] of [
      ['a%20files/b%C3%A9.png', 'file:///C:/a files/b\xc3\xa9.png', 'file:///C:/a.htm'],
      ['a files/x&amp;y.png', 'file:///C:/a%20files/x&y.png', 'file:///C:/a.htm'],
      ['a%E9.png', 'a%E9.png', 'a.htm'],
      ['../img/x.png?v=2', 'http://x.org/img/x.png?v=2', 'http://x.org/news/a.htm'],
      ['//cdn.org/x.png', 'https://cdn.org/x.png', 'https://x.org/a.htm'],
      // a header in lines, an encoded one
      ['a_files/long name.png', 'file:///C:/a_files/\r\n long name.png', 'file:///C:/a.htm'],
      ['a_files/é.png', '=?utf-8?Q?a=5Ffiles/=C3=A9.png?=', 'file:///C:/a.htm'],
      // the picture's is relative, the page has none, or says another folder than the picture
      ['a_files/x.png', 'a_files/x.png', 'file:///C:/docs/a.htm'],
      ['a_files/x.png', 'file:///C:/docs/a_files/x.png', ''],
      ['a_files/x.png', 'file:///D:/docs/a_files/x.png', 'file:///C:/a.htm'],
      ['file:///C:/docs/a_files/x.png', 'a_files/x.png', ''],
    ])
      expect([ref, written(new TextDecoder('latin1').decode(new TextEncoder().encode(ref)), loc, from)]).toEqual([ref, DATA])
    // a blank is a letter of a name, but where a header or a tag goes on in the next line
    expect(written('a_files/ab.png', 'file:///C:/a_files/a b.png')).toBe('a_files/ab.png')
    expect(written('a_files/a b.png', 'file:///C:/a_files/a\r\n b.png')).toBe(DATA)
    expect(written('a_files/\r\n   ab.png', 'file:///C:/a_files/ab.png')).toBe(DATA)
    // another picture's, one of another place, one of two that could be meant
    expect(written('image001.png', 'file:///C:/a_files/ximage001.png')).toBe('image001.png')
    expect(written('http://x.org/image001.png', 'image001.png')).toBe('http://x.org/image001.png')
    expect(html(mht([page('<img src="i.png">'), png('file:///D:/a/i.png'), png('file:///D:/b/i.png')])).text).toContain('src="i.png"')
    // two that differ in case only
    const two = html(mht([page('<img src="a.png"><img src="A.png">'), png('file:///C:/A.png'), part({ type: 'image/gif', at: 'file:///C:/a.png', how: 'base64', body: GIF })])).text
    expect(two).toContain(`<img src="${DATA_GIF}"><img src="${DATA}">`)
  })

  test('another site\'s is not taken for one that is not in the file', () => {
    const from = 'https://site.example/news/a.htm'
    const logo = (ref: string, at: string, page = from) => written(ref, at, page) !== ref
    const cases: [ref: string, at: string, page: string, found: boolean][] = [
      ['logo.png', 'https://ads.other.example/banners/logo.png', from, false],
      ['/img/logo.png', 'https://cdn.other.example/x/img/logo.png', from, false],
      ['users/bob/avatar.png', 'https://site.example/avatar.png', from, false],
      ['logo.png', '//ads.other.example/logo.png', from, false],
      ['logo.png', 'blob:https://ads.other.example/logo.png', from, false],
      ['https://site.example/news/logo.png', 'logo.png', from, false],
      // its own, and one that does not say where it is from
      ['logo.png', 'https://site.example/news/logo.png', from, true],
      ['img/logo.png', 'img/logo.png', from, true],
      ['img/logo.png', 'file:///C:/x/img/logo.png', from, true],
      // the page does not say its site: by folder and name, not by a name that every site has
      ...['', 'file:///C:/docs/a.htm'].flatMap((page): [string, string, string, boolean][] => [
        ['img/logo.png', 'https://site.example/app/img/logo.png', page, true],
        ['/img/logo.png', 'https://site.example/img/logo.png', page, true],
        ['logo.png', 'https://ads.other.example/logo.png', page, false],
        ['logo.png', 'https://ads.other.example/banners/logo.png', page, false],
        ['users/bob/avatar.png', 'https://site.example/avatar.png', page, false],
      ]),
    ]
    for (const [ref, at, page, found] of cases) expect([ref, at, page, logo(ref, at, page)]).toEqual([ref, at, page, found])
    // (a <base> says it as well; pictures of two sites say nothing of the page's)
    expect(html(mht([page('<base href="https://site.example/"><img src="logo.png">', ''), png('https://ads.other.example/logo.png')])).text).toContain('src="logo.png"')
    const { text, said } = html(mht([page('<img src="img/logo.png">', ''), png('https://a.example/x/img/logo.png'), png('https://b.example/z.png')]))
    expect(text).toContain('src="img/logo.png"')
    expect(said).toEqual(['Pictures of this web page that are not shown, and that a save leaves out: logo.png, z.png'])
  })

  test('a folder with a # in its name, a page with a query', () => {
    expect(written('i.png', 'https://x.org/a%23b/i.png', 'https://x.org/a%23b/p.htm')).toBe(DATA)
    expect(written('?chart=1', 'https://x.org/r/p.jsp?chart=1', 'https://x.org/r/p.jsp?id=7')).toBe(DATA)
  })

  test('are found by cid:, by the page\'s <base>, by a name', () => {
    expect(html(mht([page('<img src="cid:one%40x">'), png(undefined, { cid: 'one@x' })])).text).toContain(DATA)
    expect(html(mht([page('<img src="cid:one@x">'), png('cid:one@x')])).text).toContain(DATA)
    expect(html(mht([page('<base href="http://x.org/deep/"><img src="i.png">'), png('http://x.org/deep/i.png')])).text).toContain(DATA)
    expect(html(mht([page('<img src="i.png">'), png(undefined, { type: 'image/png; name="i.png"' })])).text).toContain(DATA)
  })

  test('in every transfer encoding, in a nested multipart, before the page', () => {
    const raw = atob(PNG)
    const qp = [...raw].map((c) => '=' + c.charCodeAt(0).toString(16).toUpperCase().padStart(2, '0')).join('').replace(/(.{72})/g, '$1=\r\n')
    for (const [how, body] of [['base64', PNG.replace(/(.{40})/g, '$1\r\n')], ['quoted-printable', qp], ['binary', raw], ['8bit', raw]])
      expect([how, html(mht([page('<img src="i.png">'), png('file:///C:/i.png', { how, body })])).text]).toEqual([how, `<html><body><img src="${DATA}"></body></html>`])
    const nested = mht([`Content-Type: multipart/alternative; boundary=b2\r\n\r\n${multipart([part({ type: 'text/plain', body: 'words' }), page('<img src="i.png">')], 'b2')}\r\n`, png('file:///C:/i.png')])
    expect(html(nested).text).toBe(`<html><body><img src="${DATA}"></body></html>`)
    const last = mht([png('file:///C:/i.png'), page('first'), part({ type: 'text/html', cid: 'root', at: 'file:///C:/b.htm', body: '<img src="i.png">' })], '; start="<root>"')
    expect(html(last).text).toBe(`<img src="${DATA}">`)
  })

  test('wherever a page names one: an attribute without quotes, background, styles; not in a comment, a script or a link', () => {
    const { text } = html(
      mht([
        page(
          `<style>p { background: URL( 'i.png' ) } div{background:url(i.png)}</style><script>x = 'url(i.png)'; y = '<img src="i.png">'</script><!-- <img src="i.png"> -->` +
            `<table background="i.png"><tr><td style='background-image:url("i.png")' title="a>b"></table><p style="background:url(&quot;i.png&quot;) red">` +
            `<img alt="src=i.png" src=i.png width=1><IMG SRC = 'i.png' src="other.png"><input type=image src="i.png"><a href="i.png">x</a><iframe src="i.png"></iframe>`,
        ),
        png('file:///C:/i.png'),
      ]),
    )
    expect(text).toBe(
      `<html><body><style>p { background: URL( '${DATA}' ) } div{background:url(${DATA})}</style><script>x = 'url(i.png)'; y = '<img src="i.png">'</script><!-- <img src="i.png"> -->` +
        `<table background="${DATA}"><tr><td style='background-image:url("${DATA}")' title="a>b"></table><p style="background:url(&quot;${DATA}&quot;) red">` +
        `<img alt="src=i.png" src="${DATA}" width=1><IMG SRC = '${DATA}' src="other.png"><input type=image src="${DATA}"><a href="i.png">x</a><iframe src="i.png"></iframe></body></html>`,
    )
  })

  test('an address in quotes in a style ends at its quote', () => {
    const at = 'file:///C:/a (1).png'
    for (const [open, close] of [['"', '"'], ["'", "'"], [' "', '" ']]) {
      const { text, said } = html(mht([page(`<style>p{background:url(${open}a (1).png${close}) red} q{content:"x"}</style>`), png(at)]))
      expect([text, said]).toEqual([`<html><body><style>p{background:url(${open}${DATA}${close}) red} q{content:"x"}</style></body></html>`, []])
    }
    expect(html(mht([page('<p style="background:url(&quot;a (1).png&quot;)">'), png(at)])).text).toContain(`url(&quot;${DATA}&quot;)`)
  })

  test('a srcset keeps the pictures that are in the file, or a browser would show a broken one before the src', () => {
    const gif = part({ type: 'image/gif', at: 'file:///C:/b.gif', how: 'base64', body: GIF })
    const of = (tag: string) => html(mht([page(tag), png('file:///C:/a.png'), gif])).text.replace(/^<html><body>|<\/body><\/html>$/g, '')
    expect(of('<img src="a.png" srcset="a.png 1x, a@2x.png 2x" width=5>')).toBe(`<img src="${DATA}"  width=5>`)
    expect(of('<img srcset="a.png 100w, b.gif 200w,https://x.org/c.png 300w" src="a.png">')).toBe(`<img srcset="${DATA} 100w, ${DATA_GIF} 200w" src="${DATA}">`)
    expect(of('<img src="gone.png" srcset="gone.png, b.gif 2x">')).toBe(`<img src="${DATA_GIF}" srcset="${DATA_GIF} 2x">`)
    expect(of(`<img src="${DATA}" srcset='gone.png 2x, ${DATA_GIF} 3x'>`)).toBe(`<img src="${DATA}" srcset="${DATA_GIF} 3x">`)
    // (both given as data: one is not the other)
    expect(of(`<img src="${DATA}" srcset="${DATA_GIF}">`)).toBe(`<img src="${DATA}" srcset="${DATA_GIF}">`)
    expect(of('<picture><source srcset="a.webp" type="image/webp"><img src="a.png"></picture>')).toBe(`<picture><source  type="image/webp"><img src="${DATA}"></picture>`)
    expect(of('<picture><source srcset="a.png"><img src="gone.png"></picture>')).toBe(`<picture><source srcset="${DATA}"><img src="${DATA}"></picture>`)
    // none of them is here: as it was
    expect(of('<img src="gone.png" srcset="gone.png, https://x.org/c.png 2x">')).toBe('<img src="gone.png" srcset="gone.png, https://x.org/c.png 2x">')
  })

  const of = (tag: string, ...at: string[]) => html(mht([page(tag), ...at.map((a) => png(`file:///C:/${a}`))])).text.replace(/^<html><body>|<\/body><\/html>$/g, '')
  const both = '<picture><source srcset="x.webp 1x, x2.webp 2x"><img src="x.jpg" srcset="x.jpg 1x, x2.jpg 2x"></picture>'

  test('a <picture> with only what a <source> names in the file', () => {
    // no address that is not in the file is left, which a browser would take before the one that is
    expect(of(both, 'x.webp')).toBe(`<picture><source srcset="${DATA} 1x"><img src="${DATA}" ></picture>`)
    expect(of(both, 'x2.webp')).toBe(`<picture><source srcset="${DATA} 2x"><img src="${DATA}" ></picture>`)
  })

  test('a <picture> with only what its <img> names in the file', () => {
    expect(of(both, 'x.jpg')).toBe(`<picture><source ><img src="${DATA}" ></picture>`)
    expect(of(both, 'x2.jpg')).toBe(`<picture><source ><img src="${DATA}" srcset="${DATA} 2x"></picture>`)
    expect(of('<picture><source srcset="g.webp"><img src="x.jpg" srcset="y.png 2x"></picture>', 'y.png')).toBe(`<picture><source ><img src="${DATA}" srcset="${DATA} 2x"></picture>`)
  })

  test('a <picture> of several <source>, for some screens or with no src, and what is none', () => {
    const more = '<picture><source media="(min-width:9000px)" srcset="a.png"><source type="image/webp" srcset="b.png"><img src="c.png" srcset="d.png 2x"></picture>'
    const [a, b] = ['a.png', 'b.png'].map((at) => (name: string) => (at === name ? `srcset="${DATA}"` : ''))
    for (const at of ['a.png', 'b.png', 'c.png']) expect([at, of(more, at)]).toEqual([at, `<picture><source media="(min-width:9000px)" ${a(at)}><source type="image/webp" ${b(at)}><img src="${DATA}" ></picture>`])
    // an <img> without a src
    const none = '<picture><source media="(min-width:9000px)" srcset="a.png"><img srcset="d.png 2x"></picture>'
    expect(of(none, 'a.png')).toBe(`<picture><source media="(min-width:9000px)" srcset="${DATA}"><img srcset="${DATA}"></picture>`)
    expect(of(none, 'd.png')).toBe(`<picture><source media="(min-width:9000px)" ><img srcset="${DATA} 2x"></picture>`)
    // nothing of it is in the file, or it is no <picture>: as it was
    for (const tag of [both, more, none, '<video><source src="v.mp4" srcset="a.png"><img src="x.jpg" srcset="y.jpg 2x"></video>', '<p><img src="x.jpg" srcset="y.jpg 2x"><img src="z.jpg"></p>']) expect(of(`${tag}<picture><source srcset="g.webp"><img src="i.png"></picture>`, 'i.png')).toBe(`${tag}<picture><source ><img src="${DATA}"></picture>`)
    // one <img> has nothing of another
    expect(of('<picture><img src="gone.png"><img src="gone2.png" srcset="i.png"></picture>', 'i.png')).toBe(`<picture><img src="gone.png"><img src="${DATA}" ></picture>`)
    expect(of(`<img src="${'long/'.repeat(1000)}a.gif" srcset="i.png 2x">`, 'i.png')).toBe(`<img src="${DATA}" srcset="${DATA} 2x">`)
  })

  test('a browser shows the picture it would show with all the files, or one that is in the file', () => {
    let seed = 683
    const upTo = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    const pick = <T>(all: T[]) => all[upTo(all.length)]
    const names = [...'abcde']
    const attr = (tag: string, name: string) => new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1]
    /** what a browser takes: the first <source> that fits, then the srcset of the <img> with its src; how large, as a share of the file's size */
    const shown = (html: string, width: number, scale: number): [url: string, dense: number] | undefined => {
      for (const tag of html.match(/<(?:source|img)\b[^>]*>/g)!) {
        const [, side, px] = /\((min|max)-width:(\d+)px\)/.exec(attr(tag, 'media') ?? '') ?? []
        if (side && (side === 'min' ? width < +px : width > +px)) continue
        if (attr(tag, 'type') === 'image/none') continue
        const share = /(\d+)vw/.exec(attr(tag, 'sizes') ?? '100vw')![1]
        const all = (attr(tag, 'srcset') ?? '').split(/,\s+/).filter(Boolean).map((c): [string, number] => {
          const [url, when = '1x'] = c.trim().split(/\s+/)
          return [url, when.endsWith('w') ? parseInt(when) / ((width * +share) / 100) : parseFloat(when)]
        })
        const src = tag.startsWith('<img') && attr(tag, 'src')
        if (src && !/\d+w/.test(attr(tag, 'srcset')?.replace(/data:\S+/g, '') ?? '') && !all.some(([, dense]) => dense === 1)) all.push([src, 1])
        all.sort((x, y) => x[1] - y[1])
        if (all.length) return all.find(([, dense]) => dense >= scale) ?? all.at(-1)
      }
    }
    const nameIn = (url: string) => (url.startsWith('data:') ? atob(url.split(',')[1]).at(-1)! : '')
    let same = 0
    for (let n = 0; n < 600; n++) {
      const set = () => {
        const wide = upTo(3) === 0
        return `srcset="${[...new Set(wide ? [' 300w', ' 700w', ' 1500w'] : ['', ' 2x', ' 3x'])].filter(() => upTo(3)).map((when) => `${pick(names)}.png${when}`).join(', ') || 'a.png'}"${wide ? pick([' sizes="50vw"', '']) : ''}`
      }
      const some = Array.from({ length: upTo(4) }, () => `<source${pick(['', ' media="(min-width:700px)"', ' media="(min-width:400px)"', ' media="(max-width:500px)"', ' type="image/none"', ' type="image/webp"'])} ${set()}>`)
      const src = upTo(6) > 0
      const tag = `<picture>${some.join('')}<img${src ? ` src="${pick(names)}.png"` : ''}${!src || upTo(2) ? ` ${set()}` : ''}></picture>`
      const here = upTo(3) ? names.filter(() => upTo(2)) : names
      const { text } = html(mht([page(tag), ...here.map((name) => png(`file:///C:/${name}.png`, { body: btoa(atob(PNG) + name) }))]))
      const any = here.some((name) => tag.includes(`${name}.png`))
      for (const width of [300, 450, 800])
        for (const scale of [1, 2, 3]) {
          const [url, dense] = shown(tag, width, scale)!
          const now = shown(text, width, scale)!
          const at = [tag, here.join(), width, scale]
          if (here.includes(url[0])) {
            expect([...at, nameIn(now[0]), now[1]]).toEqual([...at, url[0], dense])
            same++
          } else if (any) expect([...at, here.includes(nameIn(now[0]))]).toEqual([...at, true])
          else expect(text).toContain(tag)
        }
    }
    expect(same).toBeGreaterThan(2000)
  })

  test('one that only a srcset has is on the page, or named where it cannot be', async () => {
    const show = async (tag: string) => {
      const { paras, warnings, saved } = await open(mht([page(`<p>x${tag}</p>`), png('file:///C:/i.png')]))
      expect(saved).toContain(`srcset="${DATA} 2x"`)
      return [paras[0].runs.map((r) => r.t).join(' '), warnings]
    }
    expect(await show('<img src="gone.png" srcset="i.png 2x">')).toEqual(['text img', []])
    expect(await show('<picture><source srcset="i.png 2x"><img src="gone.png"></picture>')).toEqual(['text img', []])
    expect(await show('<img srcset="i.png 2x">')).toEqual(['text', ['Pictures of this web page that are not shown, and that a save keeps: i.png']])
    // (an SVG is none the document can show)
    const { said } = html(mht([page('<img src="gone.png" srcset="i.svg 2x">'), part({ type: 'image/svg+xml', body: '<svg/>', more: 'Content-Location: file:///C:/i.svg' })]))
    expect(said).toEqual(['Pictures of this web page that are not shown, and that a save keeps: i.svg'])
  })

  test('one that an address of the page names is not given to another address by its path', () => {
    const of = (home: string, at: string, ...refs: string[]) => {
      const { text } = html(mht([page(refs.map((r) => `<img src="${r}">`).join(''), home), png(at)]))
      return [...text.matchAll(/src="([^"]*)"/g)].map((m) => m[1] === DATA)
    }
    for (const home of ['https://site.example/news/a.htm', 'file:///C:/a.htm', '']) {
      expect([home, of(home, 'logo.png', 'logo.png', 'users/bob/logo.png')]).toEqual([home, [true, false]])
      expect([home, of(home, 'logo.png', 'users/bob/logo.png', 'logo.png')]).toEqual([home, [false, true]])
      // (nothing else names it)
      expect([home, of(home, 'logo.png', 'a_files/logo.png')]).toEqual([home, [true]])
    }
    expect(of('file:///C:/a.htm', 'file:///C:/icons/logo.png', 'logo.png', 'icons/logo.png')).toEqual([false, true])
    const { text } = html(mht([page('<img src="logo.png"><p style="background:url(icons/logo.png)"><img srcset="b/i.png 2x" src="i.png">'), png('file:///C:/icons/logo.png'), png('file:///C:/b/i.png')]))
    expect(text).toContain('<img src="logo.png">')
  })

  test('the base a Content-Base names, of the message or of the page', () => {
    const file = (top: string, more: string) => mht([part({ type: 'text/html', body: '<img src="i.png">', more }), png('http://h/d/i.png')]).replace(/^/, top)
    for (const [top, more] of [['Content-Base: http://h/d/\r\n', ''], ['', 'Content-Base: http://h/d/']])
      expect([top, html(file(top, more))]).toEqual([top, { text: `<img src="${DATA}">`, said: [] }])
    expect(html(mht([part({ type: 'text/html', body: '<img src="http://h/d/i.png">' }), png('i.png')]).replace(/^/, 'Content-Base: http://h/d/\r\n')).text).toContain(DATA)
  })

  test('one that is saved and that the document cannot show is named', async () => {
    const svg = part({ type: 'image/svg+xml', at: 'file:///C:/drawing.svg', how: 'base64', body: btoa('<svg xmlns="http://www.w3.org/2000/svg"/>') })
    const { warnings, saved } = await open(mht([page('<p>x<img src="drawing.svg"><img src="a.png"></p>'), svg, png('file:///C:/a.png')]))
    expect(saved).toContain('src="data:image/svg+xml;base64,')
    expect(warnings).toEqual(['Pictures of this web page that are not shown, and that a save keeps: drawing.svg'])
  })

  test('Word writes one twice, for itself and for others: it is shown once, and nothing is said', async () => {
    const file = mht([
      page(
        `<p>One<!--[if gte vml 1]><v:shape><v:imagedata src="a_files/image001.png" o:title=""/></v:shape><![endif]--><![if !vml]><img width=30 height=20 src="a_files/image002.gif" v:shapes="x"><![endif]></p>`,
      ),
      png('file:///C:/a_files/image001.png'),
      part({ type: 'image/gif', at: 'file:///C:/a_files/image002.gif', how: 'base64', body: GIF }),
      part({ type: 'text/xml; charset="utf-8"', at: 'file:///C:/a_files/filelist.xml', body: '<xml/>' }),
      part({ type: 'application/vnd.ms-officetheme', at: 'file:///C:/a_files/themedata.thmx', how: 'base64', body: 'UEsDBA==' }),
      part({ type: 'application/x-mso', at: 'file:///C:/a_files/oledata.mso', how: 'base64', body: 'AAAA' }),
    ])
    const { paras, warnings, saved } = await open(file)
    expect(paras[0].runs.map((r) => r.t)).toEqual(['text', 'img'])
    expect(saved).toContain(`<img width=30 height=20 src="${DATA_GIF}"`)
    expect(saved).toContain('<v:imagedata src="a_files/image001.png"')
    expect(warnings).toEqual([])
  })

  test('two parts of one address: the first counts, and nothing is said of the other', () => {
    for (const at of ['http://x.org/img/a.png', 'img/a.png']) {
      const { text, said } = html(mht([page('<img src="img/a.png"><img src="img/a.png">', 'http://x.org/a.htm'), png(at), png(at)]))
      expect([at, text.split(DATA).length - 1, said]).toEqual([at, 2, []])
    }
    // (of parts that say no folder, the one whose path is the same, else the longest)
    const near = html(mht([page('<img src="b/i.png"><img src="c/i.png">', 'http://x.org/a.htm'), png('i.png'), part({ type: 'image/gif', at: 'b/i.png', how: 'base64', body: GIF })])).text
    expect(near).toContain(`<img src="${DATA_GIF}"><img src="${DATA}">`)
  })

  test('one that is in the page already, its part of the same data: address, is not said to be missing', () => {
    for (const data of [DATA, `data:image/bmp;base64,${'A'.repeat(20_000)}`]) {
      const file = mht([page(`<img src="${data}">`), png(data, { type: 'image/bmp' })])
      expect(html(file)).toEqual({ text: `<html><body><img src="${data}"></body></html>`, said: [] })
    }
    // a name in a message is short, whatever stands for it
    const long = html(mht([page('x'), png('x'.repeat(5000) + '.png'), png(undefined, { type: `image/${'y'.repeat(5000)}` }), png(undefined, { cid: 'z'.repeat(5000) })])).said
    expect(long).toHaveLength(1)
    expect(long[0].length).toBeLessThan(400)
  })

  test('one that cannot be put in the page is named', async () => {
    const file = mht([
      page('<!--[if gte vml 1]><v:imagedata src="only.png"/><![endif]--><img src="damaged.png">'),
      png('file:///C:/only.png'),
      png('file:///C:/damaged.png', { body: '!!!! not base64 ????' }),
      part({ type: 'text/html', at: 'file:///C:/header.htm', body: '<img src="logo.png">' }),
      png('file:///C:/a%20b/logo.png'),
    ])
    const { warnings, saved } = await open(file)
    expect(warnings).toEqual(['Pictures of this web page that are not shown, and that a save leaves out: only.png, damaged.png, logo.png'])
    expect(saved).toContain('<img src="damaged.png">')
  })

  test('a part that is no picture does not get in as one', () => {
    const evil = '<html><script>alert(1)</script></html>'
    const svg = '<svg xmlns="http://www.w3.org/2000/svg" onload="alert(1)"/>'
    for (const type of ['text/html', 'image/png', 'image/svg+xml', 'image/svg', 'image/anything', 'application/javascript', 'image/png"onerror=alert(1) x="'])
      expect([type, html(mht([page('<img src="x">'), part({ type, at: 'file:///C:/x', body: evil })])).text]).toEqual([type, '<html><body><img src="x"></body></html>'])
    // one that is a picture gets the type its bytes say
    expect(html(mht([page('<img src="x">'), png('file:///C:/x', { type: 'text/html' })])).text).toContain(`<img src="${DATA}">`)
    // an SVG is one where a browser shows a picture, which runs nothing; nowhere else, and only when it says so
    const at = 'file:///C:/x'
    const text = html(mht([page('<img src=x><iframe src=x></iframe><embed src=x><object data=x></object><a href=x>x</a><script src=x></script><link href=x>'), part({ type: 'image/svg+xml', at, body: svg })])).text
    expect(text.match(/data:[^,]*/g)).toEqual(['data:image/svg+xml;base64'])
    expect(text).toStartWith(`<html><body><img src="data:image/svg+xml;base64,${btoa(svg)}"><iframe src=x>`)
    expect(html(mht([page('<img src=x>'), part({ type: 'image/png', at, body: svg })])).text).toContain('<img src=x>')
    // (and what is written cannot end the attribute it is in)
    for (const m of text.matchAll(/src="(data:[^"]*)"/g)) expect(m[1]).toMatch(/^data:image\/[a-z+.-]+;base64,[A-Za-z\d+/=]*$/)
  })

  test('a file cut short opens with what is there', async () => {
    const cut = REPORT.slice(0, REPORT.indexOf(PNG) + 80)
    const { paras, saved } = await open(cut)
    expect(paras).toHaveLength(2)
    expect(saved).toContain('src="data:image/png;base64,')
    for (let k = 90; k < REPORT.length; k += 7) expect(typeof html(REPORT.slice(0, k)).text).toBe('string')
  })
})

describe('how large the page gets', () => {
  const { again } = PAGE_LIMITS
  const { string } = ZIP_LIMITS
  afterEach(() => {
    PAGE_LIMITS.again = again
    ZIP_LIMITS.string = string
  })

  test('a picture used many times is written again up to a limit, and what is left out is said', () => {
    PAGE_LIMITS.again = 1000
    const { text, said } = html(mht([page('<img src=i.png>'.repeat(1000) + '<img src=j.png>'), png('file:///C:/i.png'), png('file:///C:/j.png')]))
    const size = DATA.length + 2
    expect(text.split(DATA)).toHaveLength(2 + Math.floor(1000 / size) + 1)
    // (another picture is not in the way of it)
    expect(text).toEndWith(`<img src="${DATA}"></body></html>`)
    expect(said).toEqual(['Pictures of this web page that are used too often to be shown everywhere, or to be saved everywhere: i.png'])
  })

  test('where there is no room for a picture twice, the <img> of the document has it, not a srcset', () => {
    PAGE_LIMITS.again = 0
    const { text, said } = html(mht([page('<picture><source srcset="i.png"><img src="i.png"></picture>'), png('file:///C:/i.png')]))
    expect(text).toContain(`<picture><source ><img src="${DATA}"></picture>`)
    expect(said).toHaveLength(1)
  })

  test('pictures that would make the text longer than a string gets stay out, and are named', () => {
    const file = mht([page('<img src=i.png><img src=j.gif>'), png('file:///C:/i.png'), part({ type: 'image/gif', at: 'file:///C:/j.gif', how: 'base64', body: GIF })])
    ZIP_LIMITS.string = file.length
    const big = file.replace('<img src=i.png>', `<img src=i.png>${' '.repeat(10)}`)
    expect(() => html(big)).toThrow('The file is too large to open')
    const pad = 'x'.repeat(400)
    const page2 = mht([page(`${pad}<img src=i.png>`), png('file:///C:/i.png', { how: 'binary', body: atob(PNG) + '\0'.repeat(3000) })])
    ZIP_LIMITS.string = page2.length
    const { text, said } = html(page2)
    expect(text).toContain('<img src=i.png>')
    expect(said).toEqual(['Pictures of this web page that are not shown, and that a save leaves out: i.png'])
  })

  test('many pictures of one name take no longer than as many of their own', () => {
    const n = 40_000
    const time = (name: (k: number) => string) => {
      const file = mht([page(Array.from({ length: n }, (_, k) => `<img src="z${k}/${name(k)}">`).join('')), ...Array.from({ length: n }, (_, k) => `Content-Location: d/${k}/${name(k)}\r\n\r\n`)])
      const t = performance.now()
      html(file)
      return performance.now() - t
    }
    const own = Math.max(time((k) => `i${k}.png`), time((k) => `i${k}.png`))
    // (each looked for among all the others: 40 times as long)
    expect(time(() => 'i.png')).toBeLessThan(own * 10)
  })

  test('an address, a base or a boundary far too long is taken for none, not read again with each picture', () => {
    const long = `https://x.org/${'a/'.repeat(500_000)}`
    // (what is put together of a long base is as long, for each picture: the memory says it whatever the machine)
    const count = 20_000
    const imgs = Array.from({ length: count }, (_, k) => `<img src="${k}.png">`).join('')
    const pics = Array.from({ length: count }, (_, k) => `Content-Location: ${k}.png\r\n\r\n`)
    const lengths: number[] = []
    const Real = globalThis.URL
    globalThis.URL = class extends Real {
      constructor(url: string, base?: string) {
        super(url, base)
        lengths.push(url.length + (base?.length ?? 0))
      }
    } as typeof URL
    try {
      for (const file of [
        mht([page(`<base href="${long}">${imgs}`), png('i.png')]),
        mht([page(imgs, long), ...pics]),
        mht([page(imgs), ...pics]).replace('MIME-Version', `Content-Location: ${long}\r\nMIME-Version`),
        mht([page(imgs), png(undefined, { cid: long }), png(long), png(undefined, { type: `image/png; name="${long}"` })]),
      ]) {
        lengths.length = 0
        html(file)
        expect(Math.max(...lengths)).toBeLessThan(6000)
        expect(lengths.reduce((a, b) => a + b, 0)).toBeLessThan(count * 1000)
      }
    } finally {
      globalThis.URL = Real
    }
    const line = '-'.repeat(200_000)
    const t = performance.now()
    html(`MIME-Version: 1.0\nContent-Type: multipart/related; boundary="${line}"\n\n${line.repeat(10)}`)
    expect(performance.now() - t).toBeLessThan(8000)
  })

  test('hostile ones are read once', () => {
    const t = performance.now()
    html(mht([page(`<img src=i.png srcset="a${','.repeat(400_000)}b">`), png('file:///C:/i.png')]))
    const n = 30_000
    html(mht([page('<img src=i.png>' + '<!--[if gte vml 1]>--><![if !vml]>'.repeat(n)), png('file:///C:/i.png')]))
    html(mht([page(`<p style="${'url( '.repeat(n)}">` + `<p style="url(${' '.repeat(4000)}x)">`.repeat(500)), png('file:///C:/i.png')]))
    html(mht([page(Array.from({ length: n }, (_, k) => `<img src=${k}/i.png>`).join('')), ...Array.from({ length: 1000 }, (_, k) => png(`file:///D:/${k}/x/i.png`))]))
    html(`Content-Type: multipart/related; boundary=b\n\n${'--b\nContent-Type: multipart/related; boundary=b\n\n'.repeat(5000)}`)
    html(mht([page('--b1 '.repeat(40_000)), png('i.png')]))
    html(mht([page('x--b1;'.repeat(40_000)), png('i.png')]))
    expect(performance.now() - t).toBeLessThan(8000)
  })
})

describe('the text of an MHTML page', () => {
  const words = (b: Uint8Array | string, name?: string) => open(b, name).then((r) => r.paras.map((p) => p.runs.map((x) => (x.t === 'text' ? x.text : '')).join('')))

  test('is read in the encoding of its part, whatever the transfer encoding', async () => {
    const one = (charset: string, body: string, how = '8bit') => mht([part({ type: `text/html${charset && `; charset=${charset}`}`, how, body })])
    expect(await words(one('windows-1252', '<p>Caf\xe9</p>'))).toEqual(['Café'])
    expect(await words(one('utf-8', '<p>Caf\xc3\xa9</p>'))).toEqual(['Café'])
    expect(await words(one('windows-1251', '<p>=CF=F0</p>', 'quoted-printable'))).toEqual(['Пр'])
    // says UTF-8 and is not, says nothing but in its <meta>, says nothing
    expect(await words(one('utf-8', '<p>Caf\xe9</p>'))).toEqual(['Café'])
    expect(await words(one('', '<meta charset=windows-1251><p>\xcf\xf0</p>'))).toEqual(['Пр'])
    expect(await words(one('', '<p>Caf\xe9</p>'))).toEqual(['Café'])
    // the whole file in UTF-16, with a byte order mark
    const wide = '\uFEFF' + REPORT.replace('Weekly', 'Wëekly')
    expect(await words(new Uint8Array(Uint16Array.from(wide, (c) => c.charCodeAt(0)).buffer))).toEqual(['Wëekly report', 'Chart: '])
    expect(await words(`\xef\xbb\xbf\r\n${REPORT}`)).toEqual(['Weekly report', 'Chart: '])
  })

  test('a message that is the page alone, one that does not name its boundary, one without a page', async () => {
    expect(html('MIME-Version: 1.0\nContent-Type: text/html\nContent-Transfer-Encoding: base64\n\n' + btoa('<p>x</p>')).text).toBe('<p>x</p>')
    expect(html('MIME-Version: 1.0\nContent-Type: multipart/related\n\n<p>x</p>').text).toBe('<p>x</p>')
    const none = mht([png('i.png')])
    expect(html(none).text).toBe(none)
  })

  test('exports written with little care are read as what they mean', async () => {
    const image = `Content-Type: image/png\nContent-Transfer-Encoding: base64\nContent-Location: i.png\n\n${PNG}\n`
    const body = '<html><body><p>x<img src="i.png"></p></body></html>'
    const file = (o: { top?: string; gap?: string; line?: string; type?: string; end?: string } = {}) => {
      const line = o.line ?? '--b1'
      return `MIME-Version: 1.0\n${o.top ?? 'Content-Type: multipart/related; boundary="b1"'}${o.gap ?? '\n\n'}${line}\nContent-Type: ${o.type ?? 'text/html; charset=utf-8'}\n\n${body}${o.end ?? '\n'}${line}\n${image}${line}--\n`
    }
    const paren = 'Content-Type: multipart/related; boundary=x(1; type="text/html"'
    const cases: Record<string, string> = {
      'as it should be': file(),
      'no line break before the boundary': file({ end: '' }),
      'no empty line after the first headers': file({ gap: '\n' }),
      'the first Content-Type indented': file({ top: '   Content-Type: multipart/related; boundary=b1' }),
      'the boundaries indented': file({ line: '   --b1' }),
      'a boundary with ( and no quotes': file({ top: paren, line: '--x(1' }),
      'more after the boundary': file().replaceAll('--b1\n', '--b1;\n'),
      'the boundary on a line of its own, not indented': file({ top: 'Content-Type: multipart/related;\nboundary="b1"' }),
      'a type without its ;': file({ type: 'text/html charset=utf-8' }),
    }
    for (const [name, text] of Object.entries(cases))
      for (const f of [text, text.replace(/\n/g, '\r\n')]) {
        const { paras, saved, warnings } = await open(f)
        expect([name, saved!.trim(), warnings]).toEqual([name, body.replace('i.png', DATA), []])
        expect([name, paras.map((p) => p.runs.map((r) => (r.t === 'text' ? r.text : r.t)).join(''))]).toEqual([name, ['ximg']])
      }
    // the boundary's letters in the page are the page's
    const inside = '<!--b1--><p>a --b1 b --b11</p>'
    expect(html(mht([part({ type: 'text/html', body: inside })])).text).toBe(inside)
  })

  test('a file in UTF-16 is read as text once: what the host or a part says of its encoding is not asked again', async () => {
    const wide = (type: string, body: string, how?: string) => new Uint8Array(Uint16Array.from('\uFEFF' + mht([part({ type, how, body })]), (c) => c.charCodeAt(0)).buffer)
    const read = async (b: Uint8Array) => (await open(b, 'page.doc', { encoding: 'utf-16le' })).paras.map((p) => p.runs.map((x) => (x.t === 'text' ? x.text : '')).join(''))
    expect(await read(wide('text/html', '<p>Café</p>'))).toEqual(['Café'])
    expect(await read(wide('text/html; charset=unicode', '<p>Café</p>'))).toEqual(['Café'])
    expect(await read(wide('text/html; charset=windows-1252', '<p>Café</p>'))).toEqual(['Café'])
    expect(await read(wide('text/html; charset=windows-1251', '<p>=CF=F0</p>', 'quoted-printable'))).toEqual(['Пр'])
    // (it is asked for a part that says nothing, in a file read as its bytes)
    expect((await open(mht([part({ type: 'text/html', how: '8bit', body: '<p>\xcf\xf0</p>' })]), 'page.doc', { encoding: 'windows-1251' })).source).toContain('Пр')
  })

  test('Excel\'s: a workbook of the first page, as before, its pictures not written into it', async () => {
    const book = mht([page('<table><tr><td>Name</td><td>12</td></tr></table><img src=i.png>', 'file:///C:/b.htm'), page('<table><tr><td>second</td></tr></table>', 'file:///C:/b_files/sheet002.htm'), png('file:///C:/i.png')])
    const { info, saved, warnings } = await open(book, 'book.xls')
    expect(info).toMatchObject({ kind: 'xlsx', imported: 'html' })
    expect([info.xlsx!.sheets.map((s) => s.name), saved, warnings]).toEqual([['book'], null, []])
  })
})

describe('a room of an MHTML page', () => {
  const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
  const join = async (hub: CollabHub, name: string) => {
    const doc = await DocumentClient.open(new File([bytesOf(REPORT) as BlobPart], 'page.doc'), { worker: false })
    const host = await docxHost(doc)
    const collab = startCollab(doc, { transport: new MemoryTransport(hub), room: 'r', user: { name } })
    for (let i = 0; i < 200 && collab.status !== 'error' && collab.status !== 'live'; i++) await sleep(5)
    return { doc, host, collab, close: () => (collab.close(), doc.destroy()) }
  }

  test('its copies hold the same document, the picture in it', async () => {
    const hub = new CollabHub()
    const [a, b] = [await join(hub, 'a'), await join(hub, 'b')]
    opInsert(a.host.editor, { a: { pa: '1', o: 8 }, f: { pa: '1', o: 8 } }, ' here')
    for (let i = 0; i < 200 && (a.collab.pending || b.collab.session.rev < 1); i++) await sleep(5)
    const runs = (x: typeof a) => (x.host.st.blocks[1] as Paragraph).runs.map((r) => (r.t === 'text' ? r.text : r.t)).join('')
    expect([runs(a), runs(b)]).toEqual(['Chart: img here', 'Chart: img here'])
    expect(await a.doc.direct('collab.digest')).toBe(await b.doc.direct('collab.digest'))
    a.close()
    b.close()
  })

  test('one edited before its pictures were read is not joined, and stays as it was', async () => {
    const hub = new CollabHub()
    const old = hub.connect(() => {})
    old.receive({ t: 'hello', room: 'r', user: { name: 'before' }, rev: HTML_REV - 1 })
    await sleep(5)
    old.receive({ t: 'ops', id: 'x1', base: 0, ops: [{ t: 'del', pid: 1 }] })
    await sleep(5)
    const now = await join(hub, 'now')
    expect(now.collab.status).toBe('error')
    expect(String(now.collab.session.error)).toContain('cannot be applied to this file as it is read now')
    expect([hub.rooms.get('r')!.rev, hub.rooms.get('r')!.seq]).toEqual([HTML_REV - 1, 1])
    now.close()
  })
})

/**
 * @p10node/markdown against the examples of CommonMark and of GitHub's extensions (test/fixtures/commonmark, #191),
 * what it does with character references (#189) and tabs (#190), that its HTML stays harmless whatever it is given,
 * and that no text makes it slow.
 */
import { describe, expect, test } from 'bun:test'
import { render } from '../packages/markdown/src/index'
import extensions from './fixtures/commonmark/gfm-extensions.json'
import spec from './fixtures/commonmark/spec.json'

interface Example {
  example: number
  section: string
  markdown: string
  html: string
}

// ---------------------------------------------------------------- the examples

const BLOCK = 'p|h[1-6]|ul|ol|li|blockquote|pre|hr|table|thead|tbody|tr|th|td|div'

/**
 * HTML without what does not matter (#191): white space beside block tags, `<br />` for `<br>` (any void element),
 * the line break before `</code>`. Inside `<pre>` nothing else is touched.
 */
function comparable(html: string): string {
  const pre: string[] = []
  const rest = html
    .replace(/<pre>[\s\S]*?<\/pre>/g, (m) => `\uE000${pre.push(m) - 1}\uE001`)
    .replace(/ \/>/g, '>')
    .replace(new RegExp(`\\s*(</?(?:${BLOCK})(?:\\s[^>]*)?>)\\s*`, 'g'), '$1')
    .trim()
  return rest.replace(/\uE000(\d+)\uE001/g, (_, i: string) => pre[Number(i)].replace('\n</code>', '</code>'))
}

/** and, for GitHub's examples, its other ways to write what is the same: alignment, checkboxes, their class */
const comparableGfm = (html: string) =>
  comparable(
    html
      .replace(/<(th|td) align="(\w+)">/g, '<$1 style="text-align:$2">')
      .replace(/ class="task-list-item"/g, '')
      .replace(/<input type="checkbox"[^>]*>/g, (m) => (m.includes('checked') ? '<input checked>' : '<input>')),
  )

const range = (from: number, to: number) => Array.from({ length: to - from + 1 }, (_, k) => from + k)

/** examples that give other HTML on purpose */
const ON_PURPOSE: Record<string, number[]> = {
  // HTML in the text is shown as text (the output is safe to set as innerHTML): blocks of HTML…
  'HTML blocks': range(148, 191),
  // …tags, comments and declarations in a line
  'Raw HTML': [...range(613, 617), 623, ...range(625, 631)],
  // …and the examples of other sections that are about HTML too
  'raw HTML in other sections': [21, 31, 201, 308, 309, 344, 475, 476, 477, 491, 494, 524, 536, 642, 643],
  // `irc:`, `a+b+c:`, `made-up-scheme:`, `localhost:` are no schemes a link may have
  'address with another scheme': [596, 598, 599, 601],
  // GitHub's extension: a bare web or mail address is a link
  'bare address': [608, 611, 612],
}

/** examples of GitHub's extensions that are not met */
const GFM_ON_PURPOSE: Record<string, number[]> = {
  'HTML is shown as text': [12, 22],
  // `xmpp:` is no scheme a link may have
  'address with another scheme': [19],
  // (GitHub drops one: here nothing of the text goes without a word)
  'a footnote without a mark is shown as text': [23],
}
/** an example whose result its source leaves open */
const GFM_ANY = '<IGNORE>\n'

const failing = (examples: Example[], same: (e: Example, out: string) => boolean) =>
  examples.filter((e) => !same(e, render(e.markdown, { diagrams: false, headingIds: false, math: false }))).map((e) => e.example)
const listed = (...groups: Record<string, number[]>[]) => groups.flatMap((g) => Object.values(g).flat()).sort((a, b) => a - b)

describe('the examples of CommonMark 0.31.2 and of GitHub’s extensions', () => {
  // (an example on the list that begins to give the spec's HTML fails this too: the list is then to be shortened)
  test('every CommonMark example gives its HTML, but those listed', () => {
    expect(spec.length).toBe(652)
    expect(failing(spec, (e, out) => comparable(out) === comparable(e.html))).toEqual(listed(ON_PURPOSE))
  })

  test('every extension example gives its HTML, but those listed', () => {
    expect(extensions.length).toBe(30)
    expect(failing(extensions, (e, out) => e.html === GFM_ANY || comparableGfm(out) === comparableGfm(e.html))).toEqual(listed(GFM_ON_PURPOSE))
  })
})

// ---------------------------------------------------------------- references and tabs

describe('@p10node/markdown: character references and tabs', () => {
  test('a reference is its character, escaped as any other; not in code (#189)', () => {
    expect(render('5 &lt; 6 &amp;&amp; x &gt; 2, &copy; 2026, a&nbsp;b, &#169; &#x1F600;')).toBe('<p>5 &lt; 6 &amp;&amp; x &gt; 2, © 2026, a\u00a0b, © 😀</p>')
    expect(render('&lt;script&gt; &nosuchname; &amp &#0; `&amp;` \\&amp;')).toBe('<p>&lt;script&gt; &amp;nosuchname; &amp;amp \ufffd <code>&amp;amp;</code> &amp;amp;</p>')
    expect(render('    &amp;')).toBe('<pre><code>&amp;amp;\n</code></pre>')
    expect(render('[a](/f&ouml; "t&ouml;")')).toBe('<p><a href="/f%C3%B6" title="tö">a</a></p>')
    expect(render('``` f&ouml;\nx\n```')).toBe('<pre><code class="language-fö">x\n</code></pre>')
    // names of more than one character, and of two code points
    expect(render('&fjlig; &ngE; &NewLine;&CounterClockwiseContourIntegral;')).toBe('<p>fj ≧̸ \n∳</p>')
  })

  test('tabs stay; where they make a block they go to the next multiple of 4 (#190)', () => {
    expect(render('```make\nall:\n\tgo build ./...\n```')).toBe('<pre><code class="language-make">all:\n\tgo build ./...\n</code></pre>')
    expect(render('```\na\tb\nab\tc\n```')).toBe('<pre><code>a\tb\nab\tc\n</code></pre>')
    expect(render('\tfoo\tbar')).toBe('<pre><code>foo\tbar\n</code></pre>')
    expect(render('col1\tcol2')).toBe('<p>col1\tcol2</p>')
    // a tab half of which is the item's indent leaves the other half to the code
    expect(render('- a\n\n\t\tcode')).toBe('<ul>\n<li><p>a</p>\n<pre><code>  code\n</code></pre></li>\n</ul>')
  })

  test('what ordinary text meets (#191)', () => {
    expect(render('**bold and *italic***')).toBe('<p><strong>bold and <em>italic</em></strong></p>')
    expect(render('Use \\`npm i\\` here')).toBe('<p>Use `npm i` here</p>')
    expect(render('[a [b [c]]](/u(v(w)))')).toBe('<p><a href="/u(v(w))">a [b [c]]</a></p>')
    expect(render('[a [b](/c) d](/e)')).toBe('<p>[a <a href="/c">b</a> d](/e)</p>')
    expect(render('[x]\n\n[x]:\n  /url\n  "title"')).toBe('<p><a href="/url" title="title">x</a></p>')
    expect(render('```\nnot closed\n')).toBe('<pre><code>not closed\n</code></pre>')
    expect(render('~one~ ~~two~~ ~~~three~~~')).toBe('<p><del>one</del> <del>two</del> ~~~three~~~</p>')
    expect(render('mail a.b@example.com.')).toBe('<p>mail <a href="mailto:a.b@example.com">a.b@example.com</a>.</p>')
  })

  test('the package’s own parts meet the new reader', () => {
    // math inside code is code, a pipe in a code span of a cell is escaped as GitHub has it
    expect(render('`$x$`')).toBe('<p><code>$x$</code></p>')
    expect(render('| a |\n|---|\n| `x \\| y` |', { headingIds: false })).toContain('<td><code>x | y</code></td>')
    // no bare link in a link, and none across the bracket that closes one
    expect(render('[see www.a.com](/u) [www.b.com ](/v)')).toBe('<p><a href="/u">see www.a.com</a> <a href="/v">www.b.com </a></p>')
    expect(render('[<https://a.com>](/u)')).toBe('<p><a href="/u">https://a.com</a></p>')
    expect(render('**http://a.com/__init__.py**')).toBe('<p><strong><a href="http://a.com/__init__.py">http://a.com/__init__.py</a></strong></p>')
    // HTML is one piece: what stands in it is not Markdown, and it is shown as written
    expect(render('<a title="*x* `y`">')).toBe('<p>&lt;a title=&quot;*x* `y`&quot;&gt;</p>')
    // the class is the info string's first word as written; what is around a diagram's name does not hide it
    expect(render('``` {mermaid}\ngraph LR\n  A --> B\n```')).toStartWith('<figure class="md-diagram md-mermaid">')
    expect(render('~~~ {.python}\nx\n~~~')).toBe('<pre><code class="language-{.python}">x\n</code></pre>')
    // the brackets of an IPv6 host are no characters to encode
    expect(render('<http://[::1]:8/a[0]>')).toBe('<p><a href="http://[::1]:8/a%5B0%5D">http://[::1]:8/a[0]</a></p>')
  })
})

// ---------------------------------------------------------------- where ordinary text decides

describe('@p10node/markdown: e-mail addresses, CJK emphasis, single tildes', () => {
  const p = (md: string) => render(md).replace(/^<p>|<\/p>$/g, '')

  test('a mail address ends in a letter: a version or an IP address after "@" is none', () => {
    for (const text of ['npm i @p10node/markdown@1.2.3', 'react@18.2.0', 'root@10.0.0.1', 'a@b.c1']) expect(p(text)).toBe(text)
    expect(p('a@b.co')).toBe('<a href="mailto:a@b.co">a@b.co</a>')
    expect(p('a.b+c@d-e.org.')).toBe('<a href="mailto:a.b+c@d-e.org">a.b+c@d-e.org</a>.')
  })

  test('Chinese, Japanese and Korean put no space around a marked word', () => {
    const cases: [string, string][] = [
      ['**中文。**中', '<strong>中文。</strong>中'],
      ['中文**「重要」**中文', '中文<strong>「重要」</strong>中文'],
      ['**注意:**这里', '<strong>注意:</strong>这里'],
      ['**注意：**API', '<strong>注意：</strong>API'],
      ['**重要！**请看', '<strong>重要！</strong>请看'],
      ['这是**“引号”**内容', '这是<strong>“引号”</strong>内容'],
      ['これは**（重要）**です', 'これは<strong>（重要）</strong>です'],
      ['**한국어(韓)**입니다', '<strong>한국어(韓)</strong>입니다'],
      ['*斜体。*后面', '<em>斜体。</em>后面'],
      ['~~删除。~~后', '<del>删除。</del>后'],
      ['**a**。中', '<strong>a</strong>。中'],
      ['「**a**」', '「<strong>a</strong>」'],
      ['中**a**中', '中<strong>a</strong>中'],
      ['𠀋**。**𠀋', '𠀋<strong>。</strong>𠀋'],
      // `_` still marks nothing inside a word
      ['_中文_中', '_中文_中'],
      ['__中。__', '<strong>中。</strong>'],
    ]
    for (const [md, html] of cases) expect([md, p(md)]).toEqual([md, html])
  })

  test('Latin text is read as the spec has it', () => {
    for (const text of ['**Wort:**Text', '**(z. B.)**x', '**«mot»**s', '**100%**ig', 'a**€5**b', '**Straße.**Ende']) expect(p(text)).toBe(text)
    expect(p('„**Wort**“ « **mot** » **l’été** l’**été** **Hinweis**: x')).toBe('„<strong>Wort</strong>“ « <strong>mot</strong> » <strong>l’été</strong> l’<strong>été</strong> <strong>Hinweis</strong>: x')
  })

  test('quotes, dashes and the ellipsis beside a Chinese character are Chinese punctuation', () => {
    const cases: [string, string][] = [
      ['iOS**“快捷指令”**功能', 'iOS<strong>“快捷指令”</strong>功能'],
      ['版本 v2**“稳定版”**发布', '版本 v2<strong>“稳定版”</strong>发布'],
      ['**“设置”**App', '<strong>“设置”</strong>App'],
      ['**“引号”**API', '<strong>“引号”</strong>API'],
      ['**‘单引号’**API', '<strong>‘单引号’</strong>API'],
      ['**等等……**App', '<strong>等等……</strong>App'],
      ['App**——重要**', 'App<strong>——重要</strong>'],
      ['**中文(说明)**next', '<strong>中文(说明)</strong>next'],
      ['**中文(note)**next', '**中文(note)**next'],
    ]
    for (const [md, html] of cases) expect([md, p(md)]).toEqual([md, html])
  })

  test('the underscores and stars that close emphasis are no part of a web address', () => {
    for (const md of ['_http://x.com_', '_www.a.com_', '__http://x.com__', '_Source: http://a.com_', '| _www.a.com_ |\n|-|', '*www.a.com*.'])
      expect([md, render(md).includes('<a href="http://')]).toEqual([md, true])
    for (const md of ['http://a_b.com', 'www.a.b_c.com_']) expect(p(md)).toBe(md)
  })

  test('no mail link inside an address with a scheme', () => {
    for (const md of ['"http://user:pw@x.com"', '[http://user:pw@x.com]', 'url=http://user:pw@x.com', 'ssh://git@host.com/x', '(git+ssh://git@host.com/a@b.co)'])
      expect([md, render(md).includes('mailto:')]).toEqual([md, false])
    // (what closes a link or code ends the address in it: Chinese puts no space after)
    for (const md of ['http://x.com a@b.co', 'ssh://h\na@b.co', '://<a@b.co', 'see:a@b.co', '://a@b.co', '[官网](https://a.com)，邮箱：a@b.co', '<https://a.com>,a@b.co', '`https://a.com`,a@b.co']) expect([md, render(md).includes('mailto:a@b.co')]).toEqual([md, true])
  })

  test('a single ~ strikes through only where _ could mark: not inside a word or a number', () => {
    for (const text of ['10~20 and 30~40', 'H~2~O', '约10~20元，30~40元', '中~删~中', 'a ~ b ~ c', '~5 and ~10', '~/src and ~/bin']) expect(p(text)).toBe(text)
    expect(p('~one~ (~two~) x~~y~~z')).toBe('<del>one</del> (<del>two</del>) x<del>y</del>z')
  })

  test('labels of spaces, spaces before a line end, a table before code, headings of one name', () => {
    expect(p('[r][ ]\n\n[r]: v')).toBe('[r][ ]')
    expect(p('[r][]\n\n[r]: v')).toBe('<a href="v">r</a>')
    // a tab is not one of the two spaces of a hard break; neither is left at the line's end
    expect(p('a  \t\nb')).toBe('a\nb')
    expect(p('a\t  \nb')).toBe('a<br>\nb')
    expect(render('a|b\n-|-\n1|2\n    code')).toEndWith('<tr><td>1</td><td>2</td></tr>\n</tbody>\n</table>\n<pre><code>code\n</code></pre>')
    const ids = (md: string) => [...render(md).matchAll(/ id="([^"]*)"/g)].map((m) => m[1])
    expect(ids('# a\n# a\n# a-1')).toEqual(['a', 'a-1', 'a-1-1'])
    expect(ids('# a-1\n# a\n# a')).toEqual(['a-1', 'a', 'a-2'])
  })

  test('a changelog that uses a few definitions thousands of times keeps every link', () => {
    const defs = Array.from({ length: 5 }, (_, k) => `[v${k}]: https://example.com/releases/${String(k).repeat(120 - 29)}`)
    defs[4] += ` "${'t'.repeat(300)}"`
    for (const uses of [1_000, 5_000]) {
      const md = `${defs.join('\n')}\n\n${Array.from({ length: uses }, (_, i) => `- fix ${i}, see [notes][v${i % 5}]`).join('\n')}\n`
      expect(render(md).split('<a href=').length - 1).toBe(uses)
    }
  })

  // (addresses and titles as written, all uses together: at most ten times the text, or 1,000,000 characters)
  test('a long definition used very often is written as often as that allows, then its uses are text', () => {
    // 6 characters written for each "é" of the text: 120,001 a use
    const md = `[a]: /${'é'.repeat(20_000)}\n\n${'[a]'.repeat(2_000)}`
    const html = render(md)
    expect(html.split('<a href=').length - 1).toBe(8)
    expect(html).toEndWith('[a][a]</p>')
    expect(html.length).toBeLessThan(1_100_000)
    // escaped characters count as they are written too
    expect(render(`[a]: /u '${'"'.repeat(1_000)}'\n\n${'[a] '.repeat(1_000)}`).split('<a href=').length - 1).toBe(Math.floor(1_000_000 / 6_002))
    // the same text in the tag each time, and the title with it
    expect(render('[b]: /é "a&b"\n\n[b] [b] ![b]')).toBe(
      '<p><a href="/%C3%A9" title="a&amp;b">b</a> <a href="/%C3%A9" title="a&amp;b">b</a> <img src="/%C3%A9" alt="b" title="a&amp;b"></p>',
    )
  })
})

// ---------------------------------------------------------------- safety

/** the elements the HTML may hold, with the attributes each may have */
const HTML_ELEMENTS: Record<string, string[]> = {
  p: [], h1: ['id'], h2: ['id'], h3: ['id'], h4: ['id'], h5: ['id'], h6: ['id'], ul: [], ol: ['start'], li: ['class'], blockquote: [], pre: [], code: ['class'],
  hr: [], br: [], em: [], strong: [], del: [], a: ['href', 'title'], img: ['src', 'alt', 'title'], table: [], thead: [], tbody: [], tr: [], th: ['style'], td: ['style'],
  input: ['type', 'disabled', 'checked'],
}
const MATHML = ['math', 'semantics', 'annotation', 'mrow', 'mi', 'mn', 'mo', 'mtext', 'mspace', 'msup', 'msub', 'msubsup', 'mfrac', 'msqrt', 'mroot', 'mover', 'munder', 'munderover', 'mtable', 'mtr', 'mtd', 'mstyle', 'merror', 'mpadded', 'mphantom']

/** the only declarations a formula is styled with: its alignment, room, rules and strikes. No text of the source */
const MATH_STYLE = (() => {
  const line = '(?:0\\.06em (?:solid|dashed)|3px double)'
  const stroke = 'linear-gradient\\(to (?:top left|top right|top|right),transparent calc\\(50% - 0\\.04em\\),currentColor calc\\(50% - 0\\.04em\\) calc\\(50% \\+ 0\\.04em\\),transparent calc\\(50% \\+ 0\\.04em\\)\\)'
  const one = `(?:text-align:(?:left|right)|padding(?:-(?:left|right|top|bottom))?:(?:0|0\\.15em|1em|2em)|border(?:-(?:left|right|top|bottom))?:${line}|border-collapse:collapse|background-image:${stroke}(?:,${stroke})*|(?:-webkit-)?print-color-adjust:exact)`
  return new RegExp(`^${one}(?:;${one})*$`)
})()

/** and the classes beside them, for a page that forbids `style` attributes */
const MATH_CLASS = (() => {
  const one = 'tex-(?:box|side-(?:top|bottom|left|right)|strike-(?:h|v|bltr|tlbr|bltr-tlbr)|left|right|pl-[012]|pr-0|ruled|rule-(?:left|right|top|bottom)-(?:solid|dashed|double))'
  return new RegExp(`^${one}(?: ${one})*$`)
})()

/** what in a piece of HTML is not allowed, as an HTML parser reads it */
async function violations(html: string): Promise<string[]> {
  const bad: string[] = []
  const value = (tag: string, name: string, raw: string) => {
    // (the only references written are these four: the value a browser reads is then known)
    if (/&(?!(?:amp|lt|gt|quot);)/.test(raw)) bad.push(`${tag} ${name}: a reference in ${raw}`)
    return raw.replace(/&(amp|lt|gt|quot);/g, (_, e: string) => ({ amp: '&', lt: '<', gt: '>', quot: '"' })[e]!)
  }
  const rewriter = new HTMLRewriter()
    .on('*', {
      element(e) {
        const math = MATHML.includes(e.tagName)
        const allowed = Object.hasOwn(HTML_ELEMENTS, e.tagName) ? HTML_ELEMENTS[e.tagName] : undefined
        if (!math && !allowed) bad.push(`element ${e.tagName}`)
        for (const [name, raw] of e.attributes) {
          if (math ? /^on|^(href|src|xlink:href|action)$/.test(name) : !allowed?.includes(name)) bad.push(`attribute ${e.tagName} ${name}`)
          if (math) {
            if (name === 'style' && !MATH_STYLE.test(raw)) bad.push(`style ${raw}`)
            if (name === 'class' && !MATH_CLASS.test(raw)) bad.push(`class ${raw}`)
            continue
          }
          const v = value(e.tagName, name, raw)
          // (the scheme as the browser's own parser reads it; an address it cannot read goes nowhere)
          const scheme = (name === 'href' || name === 'src') && URL.canParse(v, 'https://base.invalid/') ? new URL(v, 'https://base.invalid/').protocol : 'https:'
          if (name === 'href' && !/^(https?|mailto|tel|sms|ftps?):$/.test(scheme)) bad.push(`href ${v}`)
          if (name === 'src' && !/^https?:$/.test(scheme) && !/^data:image\//i.test(v)) bad.push(`src ${v}`)
          if (name === 'style' && !/^text-align:(left|center|right)$/.test(v)) bad.push(`style ${v}`)
        }
      },
    })
    .onDocument({ comments: (c) => void bad.push(`comment ${c.text}`), doctype: () => void bad.push('doctype') })
  await rewriter.transform(new Response(html)).text()
  return bad
}

const HOSTILE_URLS = [
  'javascript:alert(1)', 'JaVaScRiPt:alert(1)', 'java&#115;cript:alert(1)', '&#x6A;avascript:alert(1)', 'javascript&colon;alert(1)', 'javascript&#58;alert(1)',
  'javascript\\:alert(1)', 'java&Tab;script:alert(1)', 'java&NewLine;script:alert(1)', 'java&#9;script:alert(1)', '&#1;javascript:alert(1)', '&#32;javascript:alert(1)',
  'java\\script:alert(1)', 'vbscript:x', 'data:text/html,<script>alert(1)</script>', 'data&colon;text/html;base64,AAAA', 'file:///etc/passwd', '&amp;#106;avascript:alert(1)', '&amp;colon;',
]

describe('@p10node/markdown: the HTML is harmless', () => {
  test('a script address is none however it is written: links, pictures, autolinks, definitions', async () => {
    for (const url of HOSTILE_URLS) {
      for (const md of [`[a](${url})`, `![a](${url})`, `[a](<${url}>)`, `![a](<${url}>)`, `<${url}>`, `[r]\n\n[r]: ${url}`, `![r]\n\n[r]: <${url}>`]) {
        expect([md, await violations(render(md))]).toEqual([md, []])
      }
    }
  })

  test('a decoded tag is text, a decoded quote ends no attribute', async () => {
    expect(render('&lt;script&gt;alert(1)&lt;/script&gt;')).toBe('<p>&lt;script&gt;alert(1)&lt;/script&gt;</p>')
    expect(render('[a](/u "&quot; onclick=&quot;x")')).toBe('<p><a href="/u" title="&quot; onclick=&quot;x">a</a></p>')
    expect(render('![&quot; onerror=&quot;x](/u)')).toBe('<p><img src="/u" alt="&quot; onerror=&quot;x"></p>')
    expect(render('[a](&quot;onclick=&quot;x)')).toBe('<p><a href="%22onclick=%22x">a</a></p>')
    expect(await violations(render('``` &quot;onclick=x&gt;\n```\n\n``` a&#32;md-diagram-error\n```'))).toEqual([])
    expect(render('``` a&#32;b\n```')).toBe('<pre><code class="language-a"></code></pre>')
  })

  // (an autolink, a code span or a formula in a picture's text or a title was put into the attribute as HTML)
  test('markup in the text of a picture or in a title is text in the attribute', async () => {
    for (const md of [
      '![<http://a/onerror=alert(1)//>](x)',
      '![`a`onerror=alert(1) `b`](x)',
      '[a](x "<http://a/onmouseover=alert(1)//>")',
      '![a](x "`b`")',
      '![$x$](a.png)',
      '[t](u "$a$")',
      '![[b](http://a/onerror=alert(1)//)](x)',
      '[a](<http://b/onmouseover=alert(1)//>)',
    ]) {
      expect([md, await violations(render(md))]).toEqual([md, []])
    }
  })

  test('thousands of texts built from hostile pieces', async () => {
    let seed = 1
    const random = (n: number) => ((seed = (seed * 48271) % 2147483647), seed % n)
    const pick = <T>(list: T[]) => list[random(list.length)]
    const pieces = [
      '[', ']', '(', ')', '![', '<', '>', '"', "'", '`', '*', '_', '~', '&', '#', ';', ':', '\\', '\n', '\n\n', ' ', '\t', '|', '$', '$$', '=', '/', '{', '}', '%', '!', '-', 'x', 'a', '3',
      'javascript:', 'data:text/html,', 'data:image/png;base64,AA', 'http://', 'https://x/', 'www.', 'mailto:', '@', 'b.c', 'alert(1)', 'onerror=', '/onload=', 'style=', ' autofocus ',
      '&#x6A;', '&#58;', '&colon;', '&Tab;', '&quot;', '&lt;', '&gt;', '&#0;', '<img src=x ', '</a>', '<script>', '<!--', '-->', '- ', '> ', '1. ', '# ', '    ', '```', '~~~', '- [ ] ', '|-|\n', '[r]: ', '[r]', '\u0000', '\u0001',
    ]
    const soup = (n: number) => Array.from({ length: 1 + random(n) }, () => pick(pieces)).join('')
    const url = () => pick([() => pick(HOSTILE_URLS), () => `${pick(['http://a', '/p', '#h', 'data:image/gif;base64,AA', 'javascript:'])}${soup(3)}`, () => `http://a/${pick(['onerror=', 'onload=', 'autofocus/onfocus='])}alert(1)//`])()
    const inner = (depth: number): string => {
      if (depth > 2) return soup(4)
      const text = () => inner(depth + 1)
      return pick([
        () => `[${text()}](${url()} "${text()}")`,
        () => `![${text()}](<${url()}> '${text()}')`,
        () => `<${url()}>`,
        () => `[${text()}][r]\n\n[r]: ${url()} (${text()})\n\n`,
        () => `\`${text()}\``,
        () => `$${text()}$`,
        () => `**${text()}**`,
        () => `| ${text()} |\n|:--|\n| ${text()} |\n`,
        () => `\`\`\`${text()}\n${text()}\n\`\`\`\n`,
        () => soup(10),
        () => text() + text(),
      ])()
    }
    const broken: [string, string[]][] = []
    for (let k = 0; k < 6000 && broken.length < 5; k++) {
      const md = inner(0) + soup(6) + inner(0)
      const bad = await violations(render(md, { diagrams: false }))
      if (bad.length) broken.push([md, bad])
    }
    expect(broken).toEqual([])
  }, 120_000)
})

// ---------------------------------------------------------------- speed

/** one run, in milliseconds */
function time(md: string): number {
  const from = performance.now()
  render(md, { diagrams: false })
  return performance.now() - from
}

describe('@p10node/markdown: no text takes more than its length', () => {
  const units = (u: string) => (n: number) => u.repeat(Math.ceil(n / u.length))
  const cases: [string, (n: number) => string][] = [
    ['runs of * that open', units('*a **a ')],
    ['runs of * and _ that pair and do not', (n) => 'a_'.repeat(n / 4) + 'a*'.repeat(n / 4)],
    ['emphasis inside emphasis', (n) => '*a **a '.repeat(n / 14) + 'b' + ' a** a*'.repeat(n / 14)],
    ['~~ that nothing closes', units('~~a ')],
    ['[[[[', units('[')],
    ['![[[', units('![')],
    ['links after many [', (n) => '['.repeat(n / 2) + '[a](u)'.repeat(n / 12)],
    ['pictures inside pictures', (n) => '!['.repeat(n / 6) + 'a' + '](u)'.repeat(n / 6)],
    ['[a][', units('[a][')],
    ['[a](', units('[a](')],
    ['[a](<', units('[a](<')],
    ['[a](u "', units('[a](u "')],
    ['backticks of different lengths', (n) => Array.from({ length: Math.floor(Math.sqrt(2 * n)) }, (_, k) => '`'.repeat(k + 1) + 'a').join('')],
    ['< without >', units('<')],
    ['<a b="', units('<a b="')],
    ['<!--', units('<!--')],
    ['$ that nothing closes', units('$a ')],
    ['$$ lines', units('$$\nx\n')],
    ['quotes inside one another', (n) => '>'.repeat(n)],
    ['lists inside one another', (n) => '- '.repeat(n / 2) + 'x'],
    ['lines of 100 quotes', (n) => ('>'.repeat(100) + 'a\n').repeat(n / 102)],
    ['lazy lines', (n) => '>'.repeat(100) + 'a\n' + 'b\n'.repeat(n / 2)],
    ['many definitions, each used', (n) => Array.from({ length: n / 16 }, (_, k) => `[r${k}]: /u\n\n[r${k}]\n\n`).join('')],
    ['a definition whose title never ends', (n) => '[a]: u "' + 'x\n'.repeat(n / 2)],
    ['addresses in one run of host characters', units('_www._a')],
    ['an address with many )', (n) => 'http://a' + ')'.repeat(n)],
    ['many @', units('a@b.')],
    ['tags that are not closed', units("<a x='\"' y=\"'\" ")],
    ['a long address used many times', (n) => `[a]: ${'/é'.repeat(n / 4)}\n\n${'[a]'.repeat(n / 6)}`],
    ['a long title used many times', (n) => `[a]: /u "${'t'.repeat(n / 2)}"\n\n${'[a]'.repeat(n / 6)}`],
    ['a long line of list markers', (n) => '- '.repeat(n / 2) + 'x'],
    ['blank lines inside 100 items', (n) => '- '.repeat(100) + 'a\n' + '\n'.repeat(n)],
    ['headings of one name', units('# a\n')],
    ['addresses with "@" and "://"', units('a://u@h.co b@c.d ')],
    ['one run of "@" after "://"', (n) => '://' + 'a@'.repeat(n / 2)],
    ['web addresses before many "_"', (n) => `www.a${'_'.repeat(n)}.com`],
    ['punctuation beside runs', units('中“**”中 ……**——')],
  ]

  // (eight times the text: about eight times as long when each pass is linear, 64 when one is quadratic)
  // The best of several runs of each size, the two measured in turn: a busy machine slows both.
  test.each(cases)('%s', (_, text) => {
    const [few, many] = [text(8_000), text(64_000)]
    let small = Infinity
    let large = Infinity
    for (let k = 0; k < 5; k++) {
      small = Math.min(small, time(few))
      large = Math.min(large, time(many))
    }
    expect(large / Math.max(small, 1)).toBeLessThan(40)
  }, 60_000)

  test('emphasis and pictures 50,000 deep are written without running out of stack', () => {
    expect(render('*a **a '.repeat(25_000) + 'b' + ' a** a*'.repeat(25_000))).toContain('<em>a <strong>a ')
    expect(render('!['.repeat(50_000) + 'a' + '](u)'.repeat(50_000))).toBe('<p><img src="u" alt="a"></p>')
  }, 60_000)
})

describe('@p10node/markdown: a formula’s styles', () => {
  test('boxes, strikes and rules are styled from the fixed list, with nothing of the source', async () => {
    const md = '$$\\boxed{a}+\\cancel{b}+\\bcancel{c}+\\xcancel{d}+\\sout{e}$$\n\n$$\\begin{array}{|l||r:c|}\\hline a & b & c\\\\ \\hdashline d & e & f \\\\ \\cline{1-2}\\end{array}$$\n\n$$\\begin{aligned} a &= 1 & b &= 2 \\end{aligned}$$\n\n$$\\begin{cases} a & b \\end{cases}$$'
    const html = render(md)
    expect(html.match(/ style="/g)!.length).toBeGreaterThan(8)
    expect(await violations(html)).toEqual([])
    expect(await violations('<math><mrow style="background-image:url(x)"></mrow></math>')).toHaveLength(1)
  })
})

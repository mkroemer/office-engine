import { describe, expect, test } from 'bun:test'
import { highlight, highlightLines, languageOf, lineHighlighter, languageOfFile, type Token } from '../src/core/syntax'

/** the class of the token that holds `piece` (its `nth` occurrence in the text); the piece must lie in one token */
function cls(lang: string, text: string, piece: string, nth = 0): string {
  const toks = highlight(lang, text)
  expect(toks.map((t) => t[1]).join('')).toBe(text)
  let at = -1
  for (let k = 0; k <= nth; k++) at = text.indexOf(piece, at + 1)
  expect(at).toBeGreaterThanOrEqual(0)
  let o = 0
  for (const [c, t] of toks) {
    if (at >= o && at < o + t.length) {
      expect(at + piece.length).toBeLessThanOrEqual(o + t.length)
      return c
    }
    o += t.length
  }
  throw new Error(`${piece} not found`)
}

const joined = (toks: Token[]) => toks.map((t) => t[1]).join('')

describe('syntax: languages and names', () => {
  test('aliases and file names', () => {
    expect(languageOf('js')).toBe('javascript')
    expect(languageOf('JavaScript')).toBe('javascript')
    expect(languageOf(' TS ')).toBe('typescript')
    expect(languageOf('py')).toBe('python')
    expect(languageOf('sh')).toBe('shell')
    expect(languageOf('bash')).toBe('shell')
    expect(languageOf('yml')).toBe('yaml')
    expect(languageOf('c++')).toBe('cpp')
    expect(languageOf('C#')).toBe('csharp')
    expect(languageOf('rs')).toBe('rust')
    expect(languageOf('golang')).toBe('go')
    expect(languageOf('tsx')).toBe('tsx')
    expect(languageOf('jsx')).toBe('javascript')
    expect(languageOf('svg')).toBe('xml')
    expect(languageOf('cobol')).toBeUndefined()
    expect(languageOf('constructor')).toBeUndefined()
    expect(languageOf('')).toBeUndefined()
    expect(languageOfFile('main.ts')).toBe('typescript')
    expect(languageOfFile('script.py')).toBe('python')
    expect(languageOfFile('config.json')).toBe('json')
    expect(languageOfFile('ci.YML')).toBe('yaml')
    expect(languageOfFile('site.css')).toBe('css')
    expect(languageOfFile('lib.rs')).toBe('rust')
    expect(languageOfFile('notes.txt')).toBeUndefined()
    expect(languageOfFile('README.md')).toBeUndefined()
    expect(languageOfFile(undefined, 'application/json; charset=utf-8')).toBe('json')
    expect(languageOfFile('blob', 'text/x-python')).toBe('python')
  })

  test('an unknown language is plain text', () => {
    expect(highlight('cobol', 'MOVE A TO B.\nSTOP RUN.')).toEqual([['', 'MOVE A TO B.'], ['', '\n'], ['', 'STOP RUN.']])
    expect(highlight(undefined, 'x = 1')).toEqual([['', 'x = 1']])
    expect(highlight('text', 'if (a) "b"')).toEqual([['', 'if (a) "b"']])
  })
})

describe('syntax: JavaScript / TypeScript / JSX', () => {
  const JS = 'const greeting = "Hello";\nconsole.log(greeting) // say it\nfunction add(a, b) { return a + 0x1F + 1_000n }'
  test('keywords, strings, comments, numbers, functions', () => {
    expect(cls('javascript', JS, 'const')).toBe('k')
    expect(cls('javascript', JS, '"Hello"')).toBe('s')
    expect(cls('javascript', JS, '// say it')).toBe('c')
    expect(cls('javascript', JS, 'log')).toBe('f')
    expect(cls('javascript', JS, 'add')).toBe('f')
    expect(cls('javascript', JS, 'return')).toBe('k')
    expect(cls('javascript', JS, '0x1F')).toBe('n')
    expect(cls('javascript', JS, '1_000n')).toBe('n')
    expect(cls('javascript', JS, 'greeting', 1)).toBe('')
    // a member named like a keyword is not one
    expect(cls('javascript', 'promise.catch(e)', 'catch')).toBe('f')
    expect(cls('javascript', 'x.default', 'default')).toBe('')
  })

  test('template literals, nested, across lines', () => {
    const t = 'const s = `a ${b ? `in ${c + "}"}` : d} z`\nconst u = `line one\nline ${two}\nend` + 1'
    expect(cls('javascript', t, '`a ')).toBe('s')
    expect(cls('javascript', t, '${')).toBe('o')
    expect(cls('javascript', t, '`in ')).toBe('s')
    expect(cls('javascript', t, '"}"')).toBe('s')
    expect(cls('javascript', t, ' z`')).toBe('s')
    expect(cls('javascript', t, 'line one')).toBe('s')
    expect(cls('javascript', t, 'two')).toBe('')
    expect(cls('javascript', t, 'end`')).toBe('s')
    expect(cls('javascript', t, '1', 0)).toBe('n')
  })

  test('regular expressions and division', () => {
    const t = 'const r = /a[/]b\\/c/gi; const q = x / y / 2; s.replace(/x/g, "")'
    expect(cls('javascript', t, '/a[/]b\\/c/gi')).toBe('s')
    expect(cls('javascript', t, 'x / y')).toBe('')
    expect(cls('javascript', t, '/x/g')).toBe('s')
  })

  test('unterminated strings and comments', () => {
    const t = 'let a = "open\nlet b = 2 /* open\nstill comment\n*/ let c'
    expect(cls('javascript', t, '"open')).toBe('s')
    // a "…" string ends with its line
    expect(cls('javascript', t, 'let', 1)).toBe('k')
    expect(cls('javascript', t, 'still comment')).toBe('c')
    expect(cls('javascript', t, 'let', 2)).toBe('k')
  })

  test('JSX elements, attributes and expressions; TS generics are not elements', () => {
    const t = 'return (\n  <div className="box" onClick={() => go(1)}>\n    Hi {name} <b>there</b>\n    <Item key={k} />\n  </div>\n)\nconst x = a < b'
    expect(cls('javascript', t, '<div')).toBe('t')
    expect(cls('javascript', t, 'className')).toBe('a')
    expect(cls('javascript', t, '"box"')).toBe('s')
    expect(cls('javascript', t, 'go')).toBe('f')
    expect(cls('javascript', t, 'Hi ')).toBe('')
    expect(cls('javascript', t, 'there')).toBe('')
    expect(cls('javascript', t, 'Item')).toBe('t')
    expect(cls('javascript', t, '</')).toBe('t')
    expect(cls('javascript', t, 'const')).toBe('k')
    expect(cls('javascript', t, ' < ')).toBe('')
    const ts = 'const m = new Map<string, number>()\nfunction id<T>(x: T): T { return x }\nconst f = <T,>(v: T) => v\ninterface Point { x: number }'
    expect(cls('typescript', ts, 'string')).toBe('y')
    expect(cls('typescript', ts, 'number')).toBe('y')
    expect(cls('typescript', ts, 'Point')).toBe('y')
    expect(cls('typescript', ts, 'interface')).toBe('k')
    // after <T,> the code goes on as code, not as an element's children
    expect(cls('tsx', ts, 'interface')).toBe('k')
    expect(cls('tsx', ts, 'number', 1)).toBe('y')
    expect(cls('tsx', ts + '\nconst el = <App />', '<')).toBe('')
    expect(cls('tsx', ts + '\nconst el = <App />', 'App')).toBe('t')
  })

  test('decorators', () => {
    expect(cls('typescript', '@Component({ selector: "x" })\nclass A {}', '@Component')).toBe('m')
  })
})

describe('syntax: other languages', () => {
  test('JSON: keys, strings, numbers, constants, comments', () => {
    const t = '{\n  "name": "demo", // c\n  "n": -1.5e3,\n  "ok": true,\n  "list": [null, "a"]\n}'
    expect(cls('json', t, '"name"')).toBe('a')
    expect(cls('json', t, '"demo"')).toBe('s')
    expect(cls('json', t, '-1.5e3')).toBe('n')
    expect(cls('json', t, 'true')).toBe('n')
    expect(cls('json', t, 'null')).toBe('n')
    expect(cls('json', t, '"a"')).toBe('s')
    expect(cls('json', t, '// c')).toBe('c')
  })

  test('Python: def, class, decorators, strings with prefixes, triple quotes', () => {
    const t = '@app.route("/")\ndef home(req):\n    """Doc\n    more"""\n    x = f"{req}" + r\'\\d\'  # note\n    return None\nclass Shop(Base):\n    pass'
    expect(cls('python', t, '@app.route')).toBe('m')
    expect(cls('python', t, 'def')).toBe('k')
    expect(cls('python', t, 'home')).toBe('f')
    expect(cls('python', t, '"""Doc')).toBe('s')
    expect(cls('python', t, 'more"""')).toBe('s')
    expect(cls('python', t, 'f"{req}"')).toBe('s')
    expect(cls('python', t, "r'\\d'")).toBe('s')
    expect(cls('python', t, '# note')).toBe('c')
    expect(cls('python', t, 'None')).toBe('n')
    expect(cls('python', t, 'Shop')).toBe('y')
    // @ as an operator is not a decorator
    expect(cls('python', 'c = a @ b', '@')).toBe('')
  })

  test('CSS and SCSS: selectors, properties, values, at-rules, comments', () => {
    const t = '/* theme\n   colors */\n@media (max-width: 600px) {\n  .card > a:hover, #main {\n    color: #0b57d0 !important;\n    margin: -4px 1.5em;\n    background: url(x.png) var(--bg);\n  }\n}'
    expect(cls('css', t, 'colors */')).toBe('c')
    expect(cls('css', t, '@media')).toBe('k')
    expect(cls('css', t, 'max-width')).toBe('a')
    expect(cls('css', t, '600px')).toBe('n')
    expect(cls('css', t, '.card')).toBe('a')
    expect(cls('css', t, 'a', 3)).toBe('t')
    expect(cls('css', t, ':hover')).toBe('k')
    expect(cls('css', t, '#main')).toBe('a')
    expect(cls('css', t, 'color', 1)).toBe('a')
    expect(cls('css', t, '#0b57d0')).toBe('n')
    expect(cls('css', t, '!important')).toBe('k')
    expect(cls('css', t, '-4px')).toBe('n')
    expect(cls('css', t, 'url')).toBe('f')
    expect(cls('css', t, '--bg')).toBe('a')
    const s = '$pad: 4px;\n.nav {\n  // nested\n  &:hover { padding: $pad; }\n  li { color: red }\n}'
    expect(cls('scss', s, '$pad')).toBe('a')
    expect(cls('scss', s, '// nested')).toBe('c')
    expect(cls('scss', s, '&')).toBe('k')
    expect(cls('scss', s, 'padding')).toBe('a')
    expect(cls('scss', s, 'li')).toBe('t')
  })

  test('HTML / XML: tags, attributes, entities, comments; scripts and styles in their language', () => {
    const t = '<!doctype html>\n<p class="x" hidden data-n=3>a &amp; b</p>\n<!-- one\ntwo -->\n<script>\nconst a = "s" // c\n</script>\n<style>p { color: red }</style>'
    expect(cls('html', t, '<!doctype html>')).toBe('k')
    expect(cls('html', t, '<p')).toBe('t')
    expect(cls('html', t, 'class')).toBe('a')
    expect(cls('html', t, '"x"')).toBe('s')
    expect(cls('html', t, 'hidden')).toBe('a')
    expect(cls('html', t, '3')).toBe('s')
    expect(cls('html', t, '&amp;')).toBe('n')
    expect(cls('html', t, 'two -->')).toBe('c')
    expect(cls('html', t, 'const')).toBe('k')
    expect(cls('html', t, '// c')).toBe('c')
    expect(cls('html', t, '</script')).toBe('t')
    expect(cls('html', t, 'color')).toBe('a')
    const x = '<?xml version="1.0"?>\n<a:b xmlns:a="u"><![CDATA[<raw>]]></a:b>'
    expect(cls('xml', x, '<?xml version="1.0"?>')).toBe('m')
    expect(cls('xml', x, '<a:b')).toBe('t')
    expect(cls('xml', x, 'xmlns:a')).toBe('a')
    expect(cls('xml', x, '<raw>')).toBe('c')
  })

  test('YAML: keys, values, comments, items, anchors, block scalars', () => {
    const t = '---\nname: demo # the name\nport: 8080\non: [push, pull_request]\nsteps:\n  - run: |\n      echo hi\n      echo "x: y"\n  - "quoted key": &a yes\nafter: *a'
    expect(cls('yaml', t, '---')).toBe('k')
    expect(cls('yaml', t, 'name')).toBe('a')
    expect(cls('yaml', t, 'demo')).toBe('s')
    expect(cls('yaml', t, '# the name')).toBe('c')
    expect(cls('yaml', t, '8080')).toBe('n')
    expect(cls('yaml', t, 'push')).toBe('s')
    expect(cls('yaml', t, '-', 3)).toBe('o')
    expect(cls('yaml', t, 'run')).toBe('a')
    expect(cls('yaml', t, '|')).toBe('o')
    expect(cls('yaml', t, '      echo "x: y"')).toBe('s')
    expect(cls('yaml', t, '"quoted key"')).toBe('a')
    expect(cls('yaml', t, '&a')).toBe('m')
    expect(cls('yaml', t, 'yes')).toBe('n')
    expect(cls('yaml', t, 'after')).toBe('a')
    expect(cls('yaml', t, '*a')).toBe('m')
  })

  test('shell: commands, variables, strings, comments, here-documents', () => {
    const t = '#!/bin/bash\n# build\nNAME="w $USER"\nif [ -n "$1" ]; then\n  echo ${NAME} | tr a b > out.txt\nfi\ncat <<EOF\nraw $text\nEOF\nls -la'
    expect(cls('shell', t, '#!/bin/bash')).toBe('m')
    expect(cls('shell', t, '# build')).toBe('c')
    expect(cls('shell', t, 'NAME')).toBe('a')
    expect(cls('shell', t, '"w ')).toBe('s')
    expect(cls('shell', t, '$USER')).toBe('a')
    expect(cls('shell', t, 'if')).toBe('k')
    expect(cls('shell', t, 'then')).toBe('k')
    expect(cls('shell', t, 'echo')).toBe('f')
    expect(cls('shell', t, '${NAME}')).toBe('a')
    expect(cls('shell', t, '|')).toBe('o')
    expect(cls('shell', t, 'tr')).toBe('f')
    expect(cls('shell', t, '<<EOF')).toBe('o')
    expect(cls('shell', t, 'raw $text')).toBe('s')
    expect(cls('shell', t, 'ls')).toBe('f')
  })

  test('SQL: keywords in any case, strings, names, comments', () => {
    const t = "SELECT id, \"Name\" FROM users u -- all\nWHERE u.note = 'it''s' AND count(*) > 10;\n/* multi\nline */ select 1"
    expect(cls('sql', t, 'SELECT')).toBe('k')
    expect(cls('sql', t, 'select')).toBe('k')
    expect(cls('sql', t, '"Name"')).toBe('a')
    expect(cls('sql', t, '-- all')).toBe('c')
    expect(cls('sql', t, "'it''s'")).toBe('s')
    expect(cls('sql', t, 'count')).toBe('f')
    expect(cls('sql', t, '10')).toBe('n')
    expect(cls('sql', t, 'line */')).toBe('c')
  })

  test('Go, Rust, Java, C, C++, C#', () => {
    const go = 'package main\nfunc main() {\n\ts := `raw\nstring`\n\tvar n int = 0\n}'
    expect(cls('go', go, 'func')).toBe('k')
    expect(cls('go', go, 'main', 1)).toBe('f')
    expect(cls('go', go, 'string`')).toBe('s')
    expect(cls('go', go, 'int')).toBe('y')
    const rs = "#[derive(Debug)]\nfn f<'a>(x: &'a str) -> Option<u8> { /* a /* b */ c */ println!(\"{}\", r#\"q\"#); 'c' }"
    expect(cls('rust', rs, '#[derive(Debug)]')).toBe('m')
    expect(cls('rust', rs, "'a", 0)).toBe('k')
    expect(cls('rust', rs, 'str')).toBe('y')
    expect(cls('rust', rs, 'Option')).toBe('y')
    expect(cls('rust', rs, ' c */')).toBe('c')
    expect(cls('rust', rs, 'println')).toBe('f')
    expect(cls('rust', rs, 'r#"q"#')).toBe('s')
    expect(cls('rust', rs, "'c'")).toBe('s')
    const java = '@Override\npublic String text() {\n  return """\n    block\n    """;\n}'
    expect(cls('java', java, '@Override')).toBe('m')
    expect(cls('java', java, 'String')).toBe('y')
    expect(cls('java', java, 'block')).toBe('s')
    const cc = '#include <stdio.h>\n#define MAX 10\nint main(void) { char *s = "x"; return MAX; }'
    expect(cls('c', cc, '#include')).toBe('m')
    expect(cls('c', cc, '<stdio.h>')).toBe('s')
    expect(cls('c', cc, 'int')).toBe('y')
    expect(cls('c', cc, 'main')).toBe('f')
    expect(cls('c', cc, 'MAX', 1)).toBe('n')
    const cpp = 'auto s = R"x(a "quoted" )\nstring)x";\nclass Widget : public Base {};\nstd::vector<int> v{nullptr};'
    expect(cls('cpp', cpp, 'string)x"')).toBe('s')
    expect(cls('cpp', cpp, 'Widget')).toBe('y')
    expect(cls('cpp', cpp, 'nullptr')).toBe('n')
    const cs = 'var p = @"C:\\dir\n""quoted""";\nvar q = $"{a} b";\n#region X\npublic class C { }'
    expect(cls('csharp', cs, '""quoted"""')).toBe('s')
    expect(cls('csharp', cs, '$"{a} b"')).toBe('s')
    expect(cls('csharp', cs, '#region')).toBe('m')
    expect(cls('csharp', cs, 'class')).toBe('k')
  })

  test('Markdown: code blocks in their own language; diff; TOML', () => {
    const md = '# Title\n\n```js\nconst a = "b" // c\n```\n\n````md\n```js\nnot closed by this\n```\n````\n\ntext **bold**'
    expect(cls('markdown', md, '# Title')).toBe('h')
    expect(cls('markdown', md, 'const')).toBe('k')
    expect(cls('markdown', md, '"b"')).toBe('s')
    expect(cls('markdown', md, '// c')).toBe('c')
    expect(cls('markdown', md, '**bold**')).toBe('b')
    // a fence with a language does not close a block
    expect(cls('markdown', md, '```js', 1)).toBe('k')
    // still JavaScript inside the outer block
    expect(cls('markdown', md, 'this')).toBe('k')
    expect(cls('diff', '--- a/x\n+++ b/x\n@@ -1 +1 @@\n-old\n+new\n same', '-old')).toBe('t')
    expect(cls('diff', '--- a/x\n+++ b/x\n@@ -1 +1 @@\n-old\n+new\n same', '+new')).toBe('s')
    const toml = '[server]\nhost = "a" # c\nport = 80\ndebug = true\nnote = """\nmulti\n"""'
    expect(cls('toml', toml, '[server]')).toBe('y')
    expect(cls('toml', toml, 'host ')).toBe('a')
    expect(cls('toml', toml, '"a"')).toBe('s')
    expect(cls('toml', toml, '80')).toBe('n')
    expect(cls('toml', toml, 'multi')).toBe('s')
  })
})

describe('syntax: what opens a string or a block ends where the language ends it (#394)', () => {
  /** for each language a line, a word of it and its class: read as code when nothing before it is open */
  const AFTER: Record<string, [string, string, string]> = {
    shell: ['if true # end', 'if', 'k'], sql: ['UPDATE t -- end', 'UPDATE', 'k'], yaml: ['zz: 1 # end', 'zz', 'a'], xml: ['<zz y="1"/>', '<zz', 't'], html: ['<zz y="1">', '<zz', 't'],
    javascript: ['let zz // end', 'let', 'k'], typescript: ['let zz // end', 'let', 'k'], tsx: ['let zz // end', 'let', 'k'], rust: ['let zz; // end', 'let', 'k'], cpp: ['int zz; // end', 'int', 'y'], csharp: ['int zz; // end', 'int', 'y'],
  }
  /** the line after `code` is code, and each piece of `code` (its nth occurrence) has its class */
  const check = (lang: string, code: string, ...pieces: [string, string, number?][]) => {
    const [line, word, c] = AFTER[lang]
    const text = code + '\n' + line
    const last = highlightLines(lang, text).at(-1)!
    expect([code, last.find((t) => t[1] === word)?.[0]]).toEqual([code, c])
    if (line.includes(' end')) expect(last.at(-1)![0]).toBe('c')
    for (const [piece, want, nth] of pieces) expect([piece, cls(lang, text, piece, nth)]).toEqual([piece, want])
  }

  test('shell: a shift is not a here-document', () => {
    check('shell', 'size=$((1<<20))', ['<<', 'o'], ['20', 'n'])
    check('shell', '(( x = 1<<y ))')
    check('shell', 'x=$[1<<n]')
    check('shell', "x=$((\n  (1 + 2) <<n\n))\ncat <<E\nit's\nE", ["it's", 's'])
  })

  test('shell: here-documents, their delimiters, several on a line, in $( )', () => {
    check('shell', "cat <<\\EOF\nit's\nEOF", ['<<\\EOF', 'o'], ["it's", 's'], ['EOF', 'k', 1])
    check('shell', 'cat <<"END OF IT"\nit\'s\nEND\nEND OF IT', ['END', 's', 1], ['END OF IT', 'k', 1])
    check('shell', "cat <<A <<-'B'\none's\nB\nA\n\ttwo's\n\tB", ['B', 's', 1], ['A', 'k', 1], ["two's", 's'], ['\tB', 'k'])
    check('shell', 'x="$(cat <<EOF\nsay "it\'s\nEOF\n)"', ['cat ', ''], ['say "it\'s', 's'], ['EOF', 'k', 1])
    check('shell', "x=`cat <<EOF\nit's\nEOF\n`", ["it's", 's'])
    check('shell', 'cat <<<"it\'s"', ['"it\'s"', 's'])
    check('shell', "cat <<!\nit's\n!", ["it's", 's'])
  })

  test('shell: a backslash escapes a quote; quotes in $( ), ` ` and ${ } are their own', () => {
    check('shell', "echo it\\'s \\\" \\` \\$x", ["it\\'s", ''], ['\\$x', ''])
    check('shell', "echo $'it\\'s'", ["$'it\\'s'", 's'])
    check('shell', `x="$(echo "$y" | sed 's/"//g') z"`, ["'s/\"//g'", 's'], [' z"', 's'])
    check('shell', `x="$(( (1 + 2) * 3 ))'"`, ["'\"", 's'])
    check('shell', `x="a \`sed 's/"//'\` b"`, [' b"', 's'])
    check('shell', "x=`sed '\n  s/a/b/\n'`", ['  s/a/b/', 's'])
    check('shell', `echo "\${dir#"\${root}"/}" \${x%'}'} "\${y:-"a"}" \${z:-$(awk '{print $1}' f)}`, ['${dir#"${root}"/}', 'a'], ["${x%'}'}", 'a'])
    check('shell', `x="$(case $y in a) echo "it's";; (b|c) echo "$(d)";; esac) z"`, ["it's", 's'], [' z"', 's'])
    check('shell', 'x="$(echo case)"')
    // (a command that ends in ")" right before the ";;" of its branch)
    check('shell', `v="$(case $a in x) echo $(b);; *) echo $(c);; esac)" # it's\nif true`, ["# it's", 'c'], ['if', 'k'])
    check('shell', `v=$(case $a in x) n=$((1+2));; y) arr=(1 2);; esac) # it's\nif true`, ["# it's", 'c'], ['if', 'k'])
    check('shell', 'find . -exec rm {} \\; -print', ['\\; -print', ''])
  })

  test('shell: the end of ${…} is found past quoted braces, a lone "{", commands and apostrophes', () => {
    const rest = `; [ -z "$v" ] && { echo empty; }`
    for (const v of [`"\${v#'{'}"`, `\${v#'{'}`, `"\${v#"{"}"`, '"${v#\\{}"', '"${v#{}"', '"${v%\\}}"', `"\${v%'}'}"`, `\${v%$'\\'}'}`, '"${v:-`echo "}"`}"', `"\${v:-it's}"`, `"\${v//'{'/\${w:-'}'}}"`, `"\${v:-\${w:-it's}}"`, `"\${v:-$(awk '{print $1}' f)}"`, `\${v:-$(f; { echo '}'; })}`]) {
      check('shell', `v=${v}${rest}`, ['[', 'f', v.split('[').length - 1], ['&&', 'o'], ['empty', ''])
    }
  })

  test('SQL: a backslash escapes a quote where the line says so', () => {
    check('sql', "INSERT INTO t VALUES ('O\\'Neil', 1);", ["'O\\'Neil'", 's'], ['1', 'n'])
    check('sql', "SELECT 'the boys\\' house', '\\'', '\\\\';", ["'the boys\\' house'", 's'], ["'\\''", 's'])
    check('sql', 'SELECT "say \\"hi\\"" x;', ['"say \\"hi\\""', 'a'])
    // standard SQL, SQL Server, Oracle: a path that ends in one
    check('sql', "SELECT 'C:\\' AS a, 'D:\\', x FROM t;", ["'C:\\'", 's'], ['AS', 'k'], ["'D:\\'", 's'])
    check('sql', "SELECT x LIKE 'a\\%' ESCAPE '\\' AND y = 'b';", ['AND', 'k'])
    check('sql', "SELECT 'C:\\';")
    // (the word after a quoted name is not one of its members)
    check('sql', 'SELECT t."x" FROM t', ['FROM', 'k'])
    // a string over two lines
    check('sql', "SELECT 'one\nit\\'s two', 3;", ["it\\'s two'", 's'], ['3', 'n'])
    check('sql', "SELECT E'it\\'s\nit\\'s', 3;", ["E'it\\'s", 's'], ['3', 'n'])
  })

  test('SQL: a string that ends in a backslash, on a line that opens one over several lines; the same signs in MySQL', () => {
    check('sql', "SET @cmd = 'dir C:\\' + @d + '\n  /b';", ["'dir C:\\'", 's'], ['@d', 'a'], ["  /b'", 's'])
    check('sql', "SELECT '\\' || x || '\n';", [' || x || ', ''])
    check('sql', "SET @s = 'C:\\' + @a + ' and\nb';", ['@a', 'a'])
    check('sql', "SET @s = N'\n  COPY ''C:\\' + @f + N'''\n  WITH x';", ['@f', 'a'], ["  WITH x'", 's'])
    check('sql', "INSERT INTO t VALUES ('C:\\', '\nline');", ["'C:\\'", 's'], [', ', ''], ["line'", 's'])
    check('sql', "INSERT INTO t VALUES ('C:\\','\nline');", ["'C:\\'", 's'], ["line'", 's'])
    check('sql', "SELECT 'C:\\' AS a, '\nx';", ['AS', 'k'])
    check('sql', "SELECT 'C:\\' /* don't */ + '\nx';", ["/* don't */", 'c'])
    // MySQL: a comma, a bracket, an operator after an escaped quote, a string left open after one
    check('sql', "SELECT '(\\')', '\\'', 'dogs\\', cats', 2;", ["'(\\')'", 's'], ["'dogs\\', cats'", 's'], ['2', 'n'])
    check('sql', "SELECT 'the boys\\' and girls' FROM t;", ["'the boys\\' and girls'", 's'], ['FROM', 'k'])
    check('sql', "SELECT REPLACE(x, '\\'');", ["'\\''", 's'])
    check('sql', "SELECT '{\\'a\\' + \\'b\\'}', 2;", ["'{\\'a\\' + \\'b\\'}'", 's'], ['2', 'n'])
    check('sql', "INSERT INTO t VALUES ('O\\'Neil', '\nx');", ["'O\\'Neil'", 's'], ["x'", 's'])
  })

  test("SQL: $tag$, [name], q'[ ]', # comments", () => {
    check('sql', "SELECT $$it's$$, $q$a $$ b's$q$;", ["$$it's$$", 's'], ["$q$a $$ b's$q$", 's'])
    check('sql', "SELECT f($$it's\nnot 'done$$, 1);", ["not 'done$$", 's'], ['1', 'n'])
    // a function's body is code, and ends what it left open
    check('sql', "CREATE FUNCTION f() RETURNS int AS $body$\nBEGIN -- don't\n  RAISE 'open;\n$body$ LANGUAGE plpgsql;", ['BEGIN', 'k'], ["-- don't", 'c'], ['LANGUAGE', 'k'])
    check('sql', "DO $$ BEGIN x := 'a'; END $$;", ['BEGIN', 'k'], ["'a'", 's'])
    check('sql', "DELIMITER $$\nCREATE PROCEDURE p() BEGIN SELECT 'a'; END $$\nDELIMITER ;", ['SELECT', 'k'], ["'a'", 's'])
    check('sql', 'SELECT $1, v$session', ['$1', 'a'])
    check('sql', "SELECT [Owner's], t.[Order] FROM [My Table];", ["[Owner's]", 'a'], ['[Order]', 'a'], ['FROM', 'k'], ['[My Table]', 'a'])
    check('sql', "SELECT arr[1], arr[n], ARRAY['a', 'b'], ['c'];", ['1', 'n'], ['[n], ARRAY[', ''], ["'a'", 's'], ["'c'", 's'])
    check('sql', "SELECT q'[it's]', nq'!don't!';", ["q'[it's]'", 's'], ["nq'!don't!'", 's'])
    check('sql', "# don't\nSELECT a # b, c #>> '{a}';", ["# don't", 'c'], ["'{a}'", 's'])
  })

  test('MySQL: after "DELIMITER $$", $$ opens nothing up to the next DELIMITER', () => {
    const routine = "CREATE PROCEDURE p()\nBEGIN\n-- $$ isn't needed below\nSELECT CONCAT('$$', x), $$;\nEND $$"
    check('sql', `DELIMITER $$\n${routine}`, ["-- $$ isn't needed below", 'c'], ["'$$'", 's'])
    check('sql', `delimiter $$\n${routine}\n\n${routine}\nDELIMITER ;`, ["'$$'", 's', 1])
    check('sql', `DELIMITER $\nCREATE TRIGGER t\n/* $$ isn't\n*/ SELECT = $$ $`, ["$$ isn't", 'c'])
    // (other signs are those of the statements; the text of $$…$$ is one again after "DELIMITER ;", and with COPY's)
    check('sql', "DELIMITER //\nSELECT 'a'//\nDELIMITER ;\nSELECT $$it's$$;", ["'a'", 's'], ["$$it's$$", 's'])
    check('sql', "DELIMITER $$\nSELECT 1 $$\nDELIMITER ;;\nSELECT $$it's$$;;", ["$$it's$$", 's'])
    check('sql', "COPY t FROM STDIN\n  DELIMITER ',' CSV;\nSELECT $$it's$$;", ["$$it's$$", 's'])
    // a column of that name, its value over two lines
    check('sql', "UPDATE t SET\n  delimiter = '\n', a = 1;", ['a', ''])
    check('sql', 'DELIMITER $$ -- of the routines\nSELECT 1; -- $$ isn\'t\nEND $$', ["-- $$ isn't", 'c'])
  })

  test('YAML: a block scalar ends at the next key of its item', () => {
    check('yaml', 'steps:\n  - run: |\n      make\n\n      # it\n    env:\n      A: 1 # c', ['      make', 's'], ['      # it', 's'], ['env', 'a'], ['A', 'a'], ['# c', 'c'])
    check('yaml', '- - a: >2- # c\n        text: x\n    b: 2', ['        text: x', 's'], ['b', 'a'])
    check('yaml', '- |+\n  a: 1\n\n  b: 2\n- c: 3', ['  b: 2', 's'], ['c', 'a'])
    check('yaml', '--- |\na: 1\n---', ['a: 1', 's'])
  })

  test('JSX, HTML, XML: a value over several lines', () => {
    check('tsx', 'const a = <div className="row\n    it\'s wide" lang="x">it\'s</div>', ["    it's wide\"", 's'], ['lang', 'a'], ["it's", '', 1], ['</', 't'])
    check('javascript', "const a = <A b=\n  'c\n  d' />", ["  d'", 's'], ['/>', 't'])
    check('xml', '<path d="M0 0\nL1 1\nZ"/>', ['L1 1', 's'], ['Z"', 's'], ['/>', 't'])
    check('html', '<a class=\n  "x\n y" href=z>it\'s</a>', [' y"', 's'], ['href', 'a'], ["it's", ''])
    // a value that lost its end stays on its line
    check('html', '<a href="x>y</a>\n<p>z</p>\n<b>c</b>', ['<b', 't'])
  })

  test('JavaScript: a division after x++, x--, x!; a regular expression after "if (…)"', () => {
    check('typescript', "x = i++ / total; // don't", [' / total', ''], ["// don't", 'c'])
    check('typescript', 'x = i-- / a + b! / c // `', ['// `', 'c'])
    check('typescript', 'if (f(a)) /[`]/.test(b)\nx = !/`/.test(c)', ['/[`]/', 's'], ['/`/', 's'])
    check('javascript', 'const s = `a ${i++ / 2} ${`b ${n-- / 2}`} c`', [' c`', 's'])
    check('tsx', 'for (; i++ <n; ) a = b! <c')
  })

  test('Rust characters and lifetimes; C++ digit separators; C# raw strings', () => {
    check('rust', "let c = ('😀', 'é', '\\'', '\"', '\\u{1F600}'); fn f<'a>(x: &'static str) {}", ["'😀'", 's'], ["'\\''", 's'], ["'a", 'k'], ["'static", 'k'])
    check('rust', "macro_rules! m { ($a:lifetime) => { &'$a \"s\" } }", ['"s"', 's'])
    check('cpp', "int a = 1'000'000 + 0xFF'FF + 1'000.5f + 'a';", ["1'000'000", 'n'], ["0xFF'FF", 'n'], ["1'000.5f", 'n'], ["'a'", 's'])
    check('csharp', 'var a = $"""\n  it\'s "q" \\\n  """;\nvar b = """C:\\""";', ['  it\'s "q" \\', 's'], ['"""C:\\"""', 's'])
  })
})

describe('syntax: bounded', () => {
  const LANGS = ['javascript', 'typescript', 'tsx', 'json', 'python', 'css', 'scss', 'html', 'xml', 'yaml', 'shell', 'sql', 'go', 'rust', 'java', 'c', 'cpp', 'csharp', 'markdown', 'mermaid', 'plantuml', 'graphviz', 'diff', 'toml', 'ini']

  test('the tokens always put the text back together, whatever the text', () => {
    // pieces that open and close what the scanners follow, in random order
    const pieces = ['"', "'", '`', '${', '}', '{', '/*', '*/', '//', '#', '<', '>', '</', '/>', '<!--', '-->', '\n', ' ', 'a', '1', '.', '\\', 'r#"', '"""', "'''", '[', ']', '(', ')', ':', '- ', '|', '@x', '$x', '```', '~~~', '<script>', '</script>', 'R"x(', ')x"', '@"', '\t', '\r\n', 'é', '😀', '$(', '((', '<<E ', '\nE\n', '$$', '$a$', ' as ', "E'", "q'[", '=', '|\n', '++', '!']
    let seed = 7
    const rnd = () => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff)
    for (let round = 0; round < 40; round++) {
      let text = ''
      for (let k = 0; k < 400; k++) text += pieces[Math.floor(rnd() * pieces.length)]
      for (const lang of LANGS) {
        const toks = highlight(lang, text)
        expect(joined(toks)).toBe(text)
        expect(toks.every((t) => t[1].length > 0)).toBe(true)
        const lines = highlightLines(lang, text)
        expect(lines.length).toBe(text.split('\n').length)
      }
    }
  })

  test('a text over the limit is plain; a line over the limit is plain and keeps the state around it', () => {
    const big = 'const x = 1\n'.repeat(1000)
    expect(highlight('javascript', big, 100)).toEqual(highlight(undefined, big))
    const long = '/* open\n' + 'x'.repeat(20_000) + '\nstill */ const'
    const lines = highlightLines('javascript', long)
    expect(lines[1]).toEqual([['', 'x'.repeat(20_000)]])
    expect(lines[2][0]).toEqual(['c', 'still */'])
    expect(lines[2].at(-1)).toEqual(['k', 'const'])
  })

  test('nesting is capped', () => {
    const deep = 'const s = ' + '`${'.repeat(5_000) + '\nnext()'
    const toks = highlight('javascript', deep)
    expect(joined(toks)).toBe(deep)
  })

  test('pathological inputs stay fast', () => {
    // long lines of what opens a string, a comment, a tag, a link, an emphasis… and never closes it: a scanner that
    // looks ahead to the end of the line from each of them is quadratic (seconds here), a linear one takes milliseconds
    const text = (s: string) => Array.from({ length: 2 }, () => s.repeat(Math.floor(9_000 / s.length))).join('\n')
    const inputs = ['"', '"\\', '`', '/', '/*', '<a', '<!--', '[', '**x ', '_x ', '[x](', '<<', '-'.repeat(50), '${', 'r#', 'R"', '"""', '<http://', '#', 'a:b ', '$(', '`\\`', '${{}', '<<"', '$a$ ', 'as $$', "'\\'", '[a', '<a b="', '<a b=">', "1'"]
    let worst = 0
    let what = ''
    for (const s of inputs) {
      const t = text(s)
      for (const lang of LANGS) {
        const t0 = performance.now()
        const toks = highlight(lang, t + '\n' + lang + s)
        const ms = performance.now() - t0
        expect(joined(toks)).toBe(t + '\n' + lang + s)
        if (ms > worst) [worst, what] = [ms, `${lang} ${JSON.stringify(s)}`]
      }
    }
    expect(`${what}: ${worst < 1000 ? 'fast' : `${Math.round(worst)} ms`}`).toBe(`${what}: fast`)
  }, 120_000)

  test('an edit reads again only the lines it changed (the others come from the cache)', () => {
    const text = Array.from({ length: 200 }, (_, k) => `const v${k} = ${k} // line ${k}`).join('\n')
    const a = highlightLines('javascript', text)
    const b = highlightLines('javascript', text.replace('v100 =', 'v100 +='))
    expect(b[99]).toBe(a[99])
    expect(b[101]).toBe(a[101])
    expect(b[100]).not.toBe(a[100])
  })
})

describe('the lines of a text being edited (#458)', () => {
  const lines = Array.from({ length: 30_000 }, (_, i) => `let v${i} = ${i}`)
  const text = lines.join('\n')

  test('an edit reads only the line it changed, however long the text', () => {
    const update = lineHighlighter('javascript')
    const first = update(text)
    expect(first.read).toBe(30_000)
    // more lines than the cache of `highlight` holds: nothing is read twice
    expect(update(text).read).toBe(0)
    const typed = update('a' + text)
    expect(typed.read).toBe(1)
    expect(typed.toks[29_999]).toBe(first.toks[29_999])
    // a line put in, a line taken out
    expect(update(['a', ...lines].join('\n')).read).toBeLessThanOrEqual(2)
    expect(update(lines.slice(1).join('\n')).read).toBeLessThanOrEqual(1)
  })

  test('what opens or closes over lines is read on until the lines are as they were', () => {
    const update = lineHighlighter('javascript')
    update('a\nb\n*/\nc\nd')
    const open = update('/* a\nb\n*/\nc\nd')
    expect(open.read).toBe(3)
    expect(open.toks).toEqual(highlightLines('javascript', '/* a\nb\n*/\nc\nd'))
    expect(update('a\nb\n*/\nc\nd').read).toBe(3)
  })

  test('after any edit the lines are colored as a fresh reading colors them', () => {
    const update = lineHighlighter('javascript')
    const bits = ['a', ' ', '\n', '"', '`', '/*', '*/', '//', '{', '}', '${', "'", '\\']
    let s = 'const a = `x\n${b /* c\n*/}` // d\n'
    let seed = 1
    const rand = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    for (let i = 0; i < 3000; i++) {
      const at = rand(s.length + 1)
      s = s.slice(0, at) + (rand(3) ? bits[rand(bits.length)] : '') + s.slice(at + rand(4))
      if (s.length > 400) s = s.slice(200)
      expect(update(s).toks).toEqual(highlightLines('javascript', s))
    }
  })

  test('in the languages with a state of several parts too', () => {
    const bits = ['a', ' ', '\n', '"', "'", '`', '$(', '((', ')', '<<E\n', '\nE\n', '$$', '$a$', ' as ', "\\'", '{', '}', '${', '<a b=', '<a b="', '/>', '>', '- a: |\n', '    ', '"""', '\nDELIMITER $$\n', '\nDELIMITER ;\n']
    let seed = 5
    const rand = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    for (const lang of ['shell', 'sql', 'yaml', 'html', 'tsx', 'csharp']) {
      const update = lineHighlighter(lang)
      let s = ''
      for (let i = 0; i < 1500; i++) {
        const at = rand(s.length + 1)
        s = s.slice(0, at) + (rand(4) ? bits[rand(bits.length)] : '') + s.slice(at + rand(4))
        if (s.length > 300) s = s.slice(150)
        expect(update(s).toks).toEqual(highlightLines(lang, s))
      }
    }
  })

  test('no language: plain lines', () => {
    expect(lineHighlighter(undefined)('if\n\nx').toks).toEqual([[['', 'if']], [], [['', 'x']]])
  })
})

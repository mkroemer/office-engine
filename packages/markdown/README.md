# @p10node/markdown

Markdown → HTML that is safe to show, with ` ```mermaid `, ` ```plantuml ` and ` ```dot ` code blocks drawn as SVG, `$…$` / `$$…$$` TeX math as MathML and, on request, other code blocks colored by their language. No DOM needed, no server, no dependency.

Part of [office-engine](https://github.com/p10node/office-engine). Diagrams alone: [`@p10node/diagram`](../diagram).

## Install

```sh
npm i @p10node/markdown
```

## Use

```ts
import { render, renderTo } from '@p10node/markdown'

const html = render(markdownText)                       // string
renderTo(document.getElementById('doc')!, markdownText) // into an element
render(text, { diagrams: false, headingIds: false, math: false })
render(text, { highlight: true })                                  // code blocks colored
```

| Option       | Default | Notes                                                                                |
|--------------|---------|--------------------------------------------------------------------------------------|
| `diagrams`   | `true`  | Draw ` ```mermaid `, ` ```plantuml ` / ` ```puml `, ` ```dot ` / ` ```graphviz `     |
| `headingIds` | `true`  | `id` on headings from their text (`# Getting started` → `#getting-started`)          |
| `footnotes`  | `true`  | `[^1]` with a line `[^1]: text`: a numbered link, the notes in a list at the end      |
| `math`       | `true`  | `$…$` and `$$…$$` TeX formulas as MathML                                             |
| `bracketMath` | `false` | `\(…\)` inline and `\[…\]` display math too (else they are escaped brackets)        |
| `highlight`  | `false` | Color code blocks in a known language: their tokens in `<span class="hl-…">` (below) |

## Code colors

With `highlight: true`, a code block in a known language has its tokens wrapped in spans, for a stylesheet of the page's own (the text stays escaped, the spans carry a class only). The languages: JavaScript / TypeScript / JSX / TSX, JSON, Python, CSS / SCSS / Less, HTML / XML, YAML, shell, SQL, Go, Rust, Java, C / C++ / C#, Markdown, diff, TOML / INI, Mermaid, PlantUML, Graphviz, with their usual names (` ```js `, ` ```ts `, ` ```py `, ` ```sh `, ` ```yml `, ` ```c++ `…). Another language is left plain.

```css
.hl-comment { color: #6a737d; font-style: italic }
.hl-keyword { color: #8e3bc7 }
.hl-string { color: #1a7f37 }
.hl-number { color: #0b7a8a }
.hl-function { color: #2a51a8 }
.hl-type { color: #a3236b }
.hl-attr { color: #0b57d0 }
.hl-tag { color: #b42318 }
.hl-meta { color: #8a5a00 }
.hl-operator { color: #c2410c }
```

## What is read

- CommonMark 0.31.2. Blocks: ATX and setext headings, paragraphs, block quotes (nested, lazy lines), bullet and numbered lists (nested, tight / loose, `start`), fenced and indented code, thematic breaks, link reference definitions (quotes and lists inside one another to 100 levels; what is deeper stays as text). Tabs stay as they are; where they make a block they go to the next multiple of 4 columns
- Inline: emphasis, strong, code spans, links and pictures (inline and reference), autolinks, backslash escapes, hard line breaks, character references: every named one of HTML that ends in `;` (`&copy;`, `&nbsp;`, `&HilbertSpace;`…), `&#169;` and `&#xA9;`, outside code
- A reference definition starts a block: a line `[a]: /url` directly under a paragraph is text of that paragraph
- Addresses are percent-encoded as the spec's examples are (`/my file` → `/my%20file`, `%20` already there kept)
- GitHub: tables (column alignment), task lists, strikethrough (`~~a~~` or `~a~`), bare `https://` / `http://` / `www.` links and e-mail addresses (a bare address becomes a `mailto:` link; its last name ends in a letter, so `react@18.2.0` stays text)
- GitHub: footnotes, in the HTML GitHub writes: `[^label]` becomes `<sup class="footnote-ref">` with a link, the notes stand in `<section class="footnotes">` at the end with links back. What is under `[^label]: text` indented by four columns is of the note
- Code blocks get `class="language-…"` (and, with `highlight`, colored tokens); diagrams `<figure class="md-diagram md-<lang>">`; a diagram that cannot be drawn shows why and its code (`<div class="md-diagram-error">`)
- TeX math, read as pandoc reads it: `$…$` inline (a non-space after the opening `$`, a non-space before the closing one and no digit after it, so `$5 and $10` stays text), `$$…$$` display (over several lines too). `\$` is a dollar sign; nothing in code is math. Each formula becomes `<math>` (`display="block"` for `$$`) with the drawing in MathML and the TeX in `<annotation encoding="application/x-tex">`, which the browser draws by itself (no script, no font to load). What is read: Greek letters and symbols, operators, relations, arrows, scripts and primes, big operators with their limits, fractions, binomials, roots, `\left … \right`, accents, `\text`, the font commands (`\mathbb`, `\mathbf`, `\mathcal`…), spaces, `\color`, `\operatorname`, the named functions (`\argmin` and `\argmax` among them), `\boxed`, `\cancel` / `\bcancel` / `\xcancel` / `\sout`, and the `matrix` / `pmatrix` / `bmatrix` / `cases` / `aligned` / `gathered` / `array` environments, arrays with their rules (`|`, `||`, `:`, `\hline`, `\hdashline`, `\cline`). With `bracketMath: true`, `\(…\)` and `\[…\]` are read too, as KaTeX's auto-render does. A command it does not know is shown as written in an `<merror>`, the rest drawn; a formula it cannot read (an unclosed brace…) is its source in an `<merror>`

The drawing is MathML Core, which Chromium, Firefox and Safari draw with no stylesheet: column alignment, rules, boxes and strikes, which it has no elements or attributes for, are CSS in `style` attributes on the elements.

Each element so styled also has a class for every declaration. The `style` attributes count when the HTML is put into the page as markup (`innerHTML`) and the page's Content Security Policy forbids them (`style-src` without `'unsafe-inline'`): add this stylesheet then, from a file the policy allows, and nothing is lost. (The viewer of this repository sets styles through the CSSOM, which a policy does not forbid.)

```css
.tex-box { border: 0.06em solid; padding: 0.15em }
.tex-side-top { border-top: 0.06em solid; padding-top: 0.15em }
.tex-side-bottom { border-bottom: 0.06em solid; padding-bottom: 0.15em }
.tex-side-left { border-left: 0.06em solid; padding-left: 0.15em }
.tex-side-right { border-right: 0.06em solid; padding-right: 0.15em }
.tex-strike-h { background-image: linear-gradient(to top,transparent calc(50% - 0.04em),currentColor calc(50% - 0.04em) calc(50% + 0.04em),transparent calc(50% + 0.04em)); -webkit-print-color-adjust: exact; print-color-adjust: exact }
.tex-strike-v { background-image: linear-gradient(to right,transparent calc(50% - 0.04em),currentColor calc(50% - 0.04em) calc(50% + 0.04em),transparent calc(50% + 0.04em)); -webkit-print-color-adjust: exact; print-color-adjust: exact }
.tex-strike-bltr { background-image: linear-gradient(to top left,transparent calc(50% - 0.04em),currentColor calc(50% - 0.04em) calc(50% + 0.04em),transparent calc(50% + 0.04em)); -webkit-print-color-adjust: exact; print-color-adjust: exact }
.tex-strike-tlbr { background-image: linear-gradient(to top right,transparent calc(50% - 0.04em),currentColor calc(50% - 0.04em) calc(50% + 0.04em),transparent calc(50% + 0.04em)); -webkit-print-color-adjust: exact; print-color-adjust: exact }
.tex-strike-bltr-tlbr { background-image: linear-gradient(to top left,transparent calc(50% - 0.04em),currentColor calc(50% - 0.04em) calc(50% + 0.04em),transparent calc(50% + 0.04em)),linear-gradient(to top right,transparent calc(50% - 0.04em),currentColor calc(50% - 0.04em) calc(50% + 0.04em),transparent calc(50% + 0.04em)); -webkit-print-color-adjust: exact; print-color-adjust: exact }
.tex-left { text-align: left }
.tex-right { text-align: right }
.tex-pl-0 { padding-left: 0 }
.tex-pl-1 { padding-left: 1em }
.tex-pl-2 { padding-left: 2em }
.tex-pr-0 { padding-right: 0 }
.tex-ruled { border-collapse: collapse }
.tex-rule-top-solid { border-top: 0.06em solid }
.tex-rule-top-dashed { border-top: 0.06em dashed }
.tex-rule-top-double { border-top: 3px double }
.tex-rule-bottom-solid { border-bottom: 0.06em solid }
.tex-rule-bottom-dashed { border-bottom: 0.06em dashed }
.tex-rule-bottom-double { border-bottom: 3px double }
.tex-rule-left-solid { border-left: 0.06em solid }
.tex-rule-left-dashed { border-left: 0.06em dashed }
.tex-rule-left-double { border-left: 3px double }
.tex-rule-right-solid { border-right: 0.06em solid }
.tex-rule-right-dashed { border-right: 0.06em dashed }
.tex-rule-right-double { border-right: 3px double }
```

## Where it reads otherwise than the spec and GitHub

Three places:

- **Chinese, Japanese, Korean.** No space goes around a marked word there, so a CJK character or CJK punctuation lets `**`, `*` and `~~` open and close: `**中文。**中` and `中文**「重要」**中文` are bold, where the spec has asterisks.
- **A single `~`** strikes through only where `_` could mark emphasis, not inside a word or a number: `~one~` is struck, `10~20 and 30~40` and `H~2~O` stay text.
- **Footnotes.** A definition without a mark is shown as text (GitHub leaves it out), and marks and definitions in the text of a footnote are text.

Two marked words that touch are read as in the spec in every language: `**甲****乙**` is not two bold words.

In other scripts, emphasis marks next to punctuation inside a Latin word follow the spec: `**Wort:**Text` stays as written, as on GitHub.

## Safety

The HTML can go straight into `innerHTML`: all text is escaped and **HTML written in the Markdown is shown as text** (a tag or a comment is one piece: nothing in it is read as Markdown, and blocks of HTML are not told from paragraphs), what reference links write (addresses and titles as written, all uses together) is capped at ten times the text's length or 1,000,000 characters, whichever is more, past which a reference stays text, links keep web, mail, phone and relative targets (`javascript:` and the like become plain text), and pictures load web, relative or `data:image/…` sources only. TeX is text too: the MathML has only MathML elements with no link, its `style` attributes hold only declarations written by the library (alignment, rules, boxes, strikes: nothing from the text), and a `\color` is kept only when it is a color name or `#rgb` value. For a page whose Content Security Policy forbids `style` attributes, the stylesheet above ("TeX math") restores them.

## The spec

The repository runs the 652 examples of CommonMark 0.31.2 and the extension examples of cmark-gfm. Those that give other HTML than the spec do so on purpose: the two places above; HTML is shown as text; only web, mail, phone and relative addresses are links (`<irc://…>`, `<localhost:5001/x>` stay text); bare web and mail addresses are links, as on GitHub.

## License

MIT

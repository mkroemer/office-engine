# @p10node/office-engine

[![npm version](https://img.shields.io/npm/v/@p10node/office-engine)](https://www.npmjs.com/package/@p10node/office-engine)
[![npm downloads](https://img.shields.io/npm/dm/@p10node/office-engine)](https://www.npmjs.com/package/@p10node/office-engine)
[![CI](https://github.com/p10node/office-engine/actions/workflows/ci.yml/badge.svg)](https://github.com/p10node/office-engine/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/npm/l/@p10node/office-engine)](LICENSE)

**All-in-one office engine.** One library views and edits **DOCX / XLSX / PPTX** in the browser, and opens DOC / XLS / PPT (97-2003), RTF, OpenDocument, Apple Pages / Keynote / Numbers, Visio, PDF (with your pdf.js), e-mail, CSV, Markdown, HTML, SVG, source code and Mermaid / PlantUML / Graphviz diagrams.

- **All in one**: one component, one API and one look for every format, in place of a document viewer, a spreadsheet grid, a slide renderer, a diagram library and a conversion server wired together. Editing, comments, real-time collaboration, print and PDF export come with it.
- **Zero runtime dependencies, zero servers**: parsing, layout, formulas, diagrams and ZIP run in a Web Worker inside the library; nothing leaves the browser.
- **Built for heavy files**: loads progressively like Google Docs; a 55 GB CSV opens in a tab that stays under 1 GB of memory, XLSX goes to Excel's full 1,048,576 × 16,384 ([numbers](#performance)).
- **One engine everywhere**: a React component, a web component or one `<script>` in the browser, [standalone packages](#standalone-packages) for diagrams and Markdown, [`@p10node/convert`](#on-a-server) on a server; a desktop app is planned.

**[npm](https://www.npmjs.com/package/@p10node/office-engine)** · **[Live demo](https://p10node.github.io/office-engine/demo/)** · **[Docs](https://p10node.github.io/office-engine/)**

The demo has samples, heavy files (300k-row sheet, 305-slide deck), drag & drop your own file, edit and download.

**Real-time collaboration**

![Real-time collaboration: Ann and Bob edit one sheet side by side, Cara joins from a third browser](docs/screenshots/collab.gif)

**300k-row XLSX open in the browser**

![300k-row XLSX opening in the browser: rows stream in, then a jump to the last row](docs/screenshots/xlsx-300k.gif)

| DOCX editor                               | PPTX editor                               |
|-------------------------------------------|-------------------------------------------|
| ![DOCX editor](docs/screenshots/docx.png) | ![PPTX editor](docs/screenshots/pptx.png) |

## Install

```bash
npm install @p10node/office-engine
pnpm add @p10node/office-engine
yarn add @p10node/office-engine
bun add @p10node/office-engine
deno add npm:@p10node/office-engine
```

Peer dependencies: `react` and `react-dom` ≥ 18. `pdfjs-dist` ≥ 4 is optional, for [PDF files](docs/api.md#pdf-files) only.

## Usage

```tsx
import { DocViewer } from '@p10node/office-engine'

<DocViewer src={file} style={{ height: 600 }} />                 // File | Blob | ArrayBuffer | Uint8Array
<DocViewer src="https://cdn.example.com/report.xlsx" />          // URL → Range requests
<DocViewer src={file} editable onSave={(blob, name) => upload(blob, name)} />
```

CSS is auto-injected. Container must have a height.

Without React:

```html
<script src="office-engine.embed.js"></script>   <!-- dist/, bundles React + worker -->
<office-viewer src="/files/report.docx" style="height:600px"></office-viewer>
```

## Docs

Also online at [p10node.github.io/office-engine](https://p10node.github.io/office-engine/).

- [Features](docs/features.md): every feature, format coverage, editing, saving, browsers, limitations
- [API](docs/api.md): props, custom views, `mount()`, `<office-viewer>`, core API, CSP
- [Theming](docs/theming.md): design tokens, light / dark, loading the stylesheet yourself
- [Real-time collaboration](docs/collaboration.md)
- [Development](docs/development.md): playground, architecture, demo deploy, release

## Features

- **Formats**: DOCX / XLSX / PPTX edited and saved in their own format; DOC / XLS / PPT (97-2003), RTF, OpenDocument, CSV, text, Markdown, HTML and SVG open editable; Pages, Keynote, Numbers, Visio, PDF (with your pdf.js) and e-mail are view only; password-protected Office files open with their password
- **Fast on heavy files**: lazy ZIP, HTTP Range requests and a streaming parser in a Web Worker; only the visible pages, cells and slides render
- **Editing**: a Google Docs-style toolbar; DOCX text, styles, lists, images, tables and tracked changes; XLSX cells, formats and formulas (540+ functions of Excel and Google Sheets); PPTX text, shapes, images, slides and slideshow
- **Pages like Word's**: DOCX paragraphs and tables are cut across pages the way Word cuts them, with footnotes, widow / orphan control and repeated header rows
- **Fast save**: only the edited parts are regenerated, everything else keeps its original bytes
- **Markdown, diagrams and code**: Mermaid, PlantUML and Graphviz drawn by a built-in layout engine, TeX math, syntax colors, the source side by side with the document
- **Comments and real-time collaboration**: threads with replies and @mentions, stored the way Office stores them; live edits and cursors, offline edits synced on reconnect
- **File menu**: new, open, import CSV, download as PDF / HTML / text / CSV, print
- **Made to fit a host**: dark mode and design tokens, a translatable UI (English, German, Simplified Chinese), numbers and dates in a locale, your own fonts
- **Embed anywhere**: React component, hook, vanilla `mount()`, `<office-viewer>` web component, single `<script>` file

Every feature in detail, with format coverage, browsers and limitations: [Features](docs/features.md).

## Performance

| File                                 | Size    | First paint | Fully loaded       |
|--------------------------------------|---------|-------------|--------------------|
| DOCX 20k paragraphs                  | 1.2 MB  | ~320 ms     | 2012 pages in ~3 s |
| CSV 1M rows × 10 cols                | 99.1 MB | ~390 ms     | ~2.7 s             |
| CSV 25M rows × 10 cols (rows paged)  | 2.61 GB | ~400 ms     | ~14 s              |
| CSV 100M rows × 10 cols (rows paged) | 10.6 GB | ~690 ms     | ~50 s              |
| CSV 500M rows × 10 cols (rows paged) | 55 GB   | ~2.8 s      | ~4.5 min           |
| XLSX 300k rows × 12 cols             | 24.8 MB | ~320 ms     | ~2.5 s             |
| PPTX 305 slides                      | 0.3 MB  | ~210 ms     | on-demand          |

Measured in headless Chromium on an Apple M1 Pro (November 2026), from the moment the file is given to a viewer already on the page, read from a URL. The 100M and 500M rows are from an earlier measurement.

## Standalone packages

The renderers also ship on their own, to show diagrams and Markdown in any page without the viewer: no DOM needed, no server, no dependency.

| Package                                  | For                                                                 | Size (gzip) |
|------------------------------------------|---------------------------------------------------------------------|-------------|
| [`@p10node/diagram`](packages/diagram)   | Mermaid, PlantUML and Graphviz; draws every diagram block of a page | 55 KB       |
| [`@p10node/mermaid`](packages/mermaid)   | Mermaid → SVG                                                       | 33 KB       |
| [`@p10node/plantuml`](packages/plantuml) | PlantUML → SVG (no Java)                                            | 42 KB       |
| [`@p10node/graphviz`](packages/graphviz) | Graphviz DOT → SVG (no WebAssembly)                                 | 21 KB       |
| [`@p10node/markdown`](packages/markdown) | Markdown → safe HTML, diagrams drawn, code colored, TeX as MathML   | 104 KB      |

```ts
import { render } from '@p10node/mermaid'
document.getElementById('out')!.innerHTML = render('graph LR\n  A --> B').svg
```

## On a server

[`@p10node/convert`](packages/convert) runs the engine in Node or Bun, on worker threads, to convert files without LibreOffice: DOC / XLS / PPT, RTF, OpenDocument, Pages / Keynote / Numbers, Visio, CSV, Markdown and HTML to DOCX / XLSX / PPTX, presentations, documents and spreadsheets to PDF, documents to text, Markdown or HTML, spreadsheets to CSV / TSV and presentations to text. A function, a command and an HTTP service with Gotenberg's routes, in a Docker image of Node, the bundle and fonts.

```sh
office-convert report.doc                                   # report.docx
curl -F files=@report.doc http://localhost:3000/convert -o report.docx
curl -F files=@deck.pptx http://localhost:3000/forms/libreoffice/convert -o deck.pdf   # Gotenberg's route
```

## Sponsors

[![Drumee](docs/sponsors/drumee.svg)](https://drumee.com/)

[Drumee](https://drumee.com/) is the main sponsor of office-engine. [Become a sponsor](https://github.com/sponsors/p10node).

## License

[MIT](LICENSE) © p10node

The definitions of the preset shapes ([presets.ts](src/core/pptx/presets.ts)) are generated from ECMA-376's own table and are © Ecma International, under [its copyright notice](src/core/pptx/presets.ts), which the builds carry in `THIRD_PARTY_LICENSES.txt`.

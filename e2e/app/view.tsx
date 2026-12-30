/** Fixture: a view on its own (the one of the file's kind), as a host that builds its own UI has it (docs/api.md). `__views(n)`: so many of the one client; `__wait(on)`: something beside them is waited for */
import { StrictMode, Suspense, useState } from 'react'
import { createRoot } from 'react-dom/client'
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url'
import { DocxView, PdfView, PptxView, useDocument, useThemeRoot, XlsxView, type DocumentClient } from '../../src'
import '../../src/react/styles.css'

window.__events = []
const query = new URLSearchParams(location.search)
const src = query.get('file')!

let come = () => {}
let waited: Promise<void> | null = null
function Waiting() {
  if (waited) throw waited
  return null
}

async function pdfjs() {
  const lib = await import('pdfjs-dist')
  lib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl
  return lib
}

function View({ client }: { client: DocumentClient }) {
  if (src.endsWith('.pdf')) return <PdfView client={client} pdfjs={pdfjs} />
  return client.kind === 'xlsx' ? <XlsxView client={client} /> : client.kind === 'pptx' ? <PptxView client={client} /> : <DocxView client={client} />
}

function App() {
  const { client, retry } = useDocument(src)
  const [views, setViews] = useState(Number(query.get('views') ?? 1))
  const [, draw] = useState({})
  const wait = (on: boolean) => {
    if (on) waited = new Promise((r) => (come = r))
    else (waited = null), come()
    draw({})
  }
  Object.assign(window, { __client: client, __retry: retry, __views: setViews, __wait: wait })
  const root = useThemeRoot()
  return client && (
    <Suspense fallback={<p id="waiting" />}>
      {Array.from({ length: views }, (_, i) => <div key={i} className={root.className} style={{ ...root.style, height: 600 }}><View client={client} /></div>)}
      <Waiting />
    </Suspense>
  )
}
createRoot(document.getElementById('root')!).render(query.has('strict') ? <StrictMode><App /></StrictMode> : <App />)

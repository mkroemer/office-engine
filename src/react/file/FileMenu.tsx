import { useEffect, useRef, useState } from 'react'
import { NAME } from '../../about'
import { fileBase } from '../../core/names'
import type { DocKind } from '../../core/opc'
import type { FileKind } from '../../core/worker/protocol'
import type { FileOps } from '../common/Slots'
import { download, Dropdown, pickFiles, type DropOption, type IconName } from '../edit/Toolbar'
import { OPEN_ACCEPT } from './importFile'
import { exportHtml, printDocument } from './print'
import { useStrings } from '../strings'
import { shortcut } from '../common/keys'

const EXT: Record<FileKind, string> = { docx: '.docx', xlsx: '.xlsx', pptx: '.pptx', pdf: '.pdf' }

const TEXT_FORMATS: Record<FileKind, { id: 'txt' | 'md' | 'csv' | 'tsv'; ext: string; mime: string }[]> = {
  docx: [
    { id: 'txt', ext: '.txt', mime: 'text/plain' },
    { id: 'md', ext: '.md', mime: 'text/markdown' },
  ],
  xlsx: [
    { id: 'csv', ext: '.csv', mime: 'text/csv' },
    { id: 'tsv', ext: '.tsv', mime: 'text/tab-separated-values' },
  ],
  pptx: [{ id: 'txt', ext: '.txt', mime: 'text/plain' }],
  pdf: [{ id: 'txt', ext: '.txt', mime: 'text/plain' }],
}

/** Host-provided File menu entry (Share, Version history…). */
export interface FileMenuItem {
  label: string
  /** built-in icon name */
  icon?: IconName
  /** shortcut / note on the right */
  hint?: string
  disabled?: boolean
  onClick: () => void
}

export interface FileActionsOptions {
  kind: FileKind | undefined
  /** extension of the Office file when it is not the plain one of its kind (".xlsm", ".dotx"…) */
  ext?: string
  /** file name without extension */
  base: string
  /** of a file saved in its own format (Markdown, HTML): the *Download as* entry of that format, which gives what Save writes */
  source?: { action: string; ext: string; download: () => Promise<void> }
  /** New / Open (replace the document) */
  canOpen: boolean
  /** Import into the document (spreadsheets) */
  canImport: boolean
  canSave: boolean
  canDownload: boolean
  ops: { current: FileOps | null }
  /** what is shown has no text to download */
  noText?: boolean
  create: (kind: DocKind) => void
  open: (file: File) => void
  save: () => Promise<void>
  /** the document in its own format */
  downloadOriginal: () => Promise<void>
  /** an OpenDocument file saved in its own format: downloads it as the Word document */
  office?: () => Promise<void>
  /** a picture file (SVG): downloads are the Word document, PDF and the picture itself */
  picture?: { label: string; ext: string; download: () => Promise<void> }
  /** a mail message's attachments: each is saved from the menu; `in`: those of an attached message, under its name */
  attachments?: { name: string; size: string; in?: { message: number; path: string[] }; download: () => Promise<void> }[]
  rename?: () => void
  details?: () => void
  /** About the library: offered with or without a document */
  about?: () => void
  close?: () => void
  extra: FileMenuItem[]
  notify: (message: string) => void
}

export interface FileActions {
  options: DropOption<string>[]
  busy: boolean
  run: (action: string) => void
  /** pages for paper are being made, and take long enough to be said: gives them up */
  cancel?: () => void
}

/** "Attachments", or for an attached message's: "Attachments › its subject" (of a long way down, its end) */
function attachmentsHead(word: string, path: string[] = []): string {
  const short = path.slice(-2).map((s) => (s.length > 40 ? `${s.slice(0, 39).replace(/[\ud800-\udbff]$/, '')}…` : s))
  return [word, ...(path.length > 2 ? ['…'] : []), ...short].join(' › ')
}

/** how long pages may take to be made before this is said, with a way to give them up */
const SAID_AFTER = 600

/** actions that open a picker / dialog right away (no busy state) */
const QUICK = /^(new:|open$|import$|rename$|details$|about$|close$|extra:)/

/** File menu entries and their actions (also used by the Ctrl+O / Ctrl+P shortcuts). */
export function useFileActions(o: FileActionsOptions): FileActions {
  const t = useStrings()
  const [busy, setBusy] = useState(false)
  const busyRef = useRef(false)
  const [preparing, setPreparing] = useState<AbortController | null>(null)
  // (the viewer gone: nothing is printed any more)
  const making = useRef<AbortController | null>(null)
  useEffect(() => () => making.current?.abort(), [])
  const opts = useRef(o)
  opts.current = o
  const kind = o.kind

  const options: DropOption<string>[] = []
  const section = (items: DropOption<string>[]) => {
    if (!items.length) return
    items[0] = { ...items[0], sep: options.length > 0 }
    options.push(...items)
  }
  section(
    o.canOpen
      ? [
          { value: 'new:docx', label: t.file.newDocx, icon: 'doc', head: t.file.new },
          { value: 'new:xlsx', label: t.file.newXlsx, icon: 'table' },
          { value: 'new:pptx', label: t.file.newPptx, icon: 'slides' },
          { value: 'open', label: t.file.open, icon: 'open', hint: shortcut('mod+o', t), sep: true },
        ]
      : [],
  )
  if (o.canImport && kind === 'xlsx') options.push({ value: 'import', label: t.file.importCsv, icon: 'table', sep: !o.canOpen && options.length > 0 })
  const fileItems: DropOption<string>[] = []
  if (kind && o.canSave) fileItems.push({ value: 'save', label: t.file.save, icon: 'save', hint: shortcut('mod+s', t) })
  if (kind && o.rename) fileItems.push({ value: 'rename', label: t.file.rename, icon: 'edit' })
  section(fileItems)
  if (o.canDownload && kind) {
    section([
      { value: 'original', label: o.office ? t.converted.odt : t.kind[kind], icon: kind === 'pdf' ? 'pdf' : 'save', hint: o.ext || EXT[kind], head: t.file.downloadAs },
      ...(o.office ? [{ value: 'office', label: t.kind[kind], icon: 'save', hint: EXT[kind] } as const] : []),
      // (a PDF file is its own PDF, and is not laid out as a web page: its text is what there is to export)
      ...(kind === 'pdf' ? [] : [{ value: 'pdf', label: t.file.pdf, icon: 'pdf', hint: '.pdf' } as const]),
      ...(o.picture
        ? [{ value: 'picture', label: o.picture.label, icon: 'image', hint: o.picture.ext } as const]
        : [
            ...(kind === 'pdf' ? [] : [{ value: 'html', label: kind === 'xlsx' ? t.file.htmlSheet : t.file.html, icon: 'html', hint: o.source?.action === 'html' ? o.source.ext : '.html' } as const]),
            ...(o.noText ? [] : TEXT_FORMATS[kind]).map((f) => ({ value: 'text:' + f.id, label: t.file[f.id], icon: 'doc', hint: o.source?.action === 'text:' + f.id ? o.source.ext : f.ext }) as const),
          ]),
    ])
  }
  if (o.canDownload && kind && o.attachments?.length) {
    const all = o.attachments
    section(
      all.map((a, i) => {
        // (a heading for the message's own, and one for those of each attached message)
        const first = !i || a.in?.message !== all[i - 1].in?.message
        const head = first ? { head: attachmentsHead(t.file.attachments, a.in?.path), sep: i > 0 } : {}
        return { value: `attachment:${i}`, label: a.name, file: true, icon: 'save', hint: a.size, ...head } as DropOption<string>
      }),
    )
  }
  const tail: DropOption<string>[] = []
  if (kind && o.details) tail.push({ value: 'details', label: t.file.details, icon: 'info' })
  if (kind && o.canDownload) tail.push({ value: 'print', label: t.file.print, icon: 'print', hint: shortcut('mod+p', t) })
  section(tail)
  section(o.extra.map((x, i) => ({ value: `extra:${i}`, label: x.label, icon: x.icon, hint: x.hint, disabled: x.disabled })))
  if (o.about) section([{ value: 'about', label: t.about.title(NAME), icon: 'help' }])
  if (o.close) section([{ value: 'close', label: t.file.close, icon: 'close' }])

  const exec = async (action: string) => {
    const c = opts.current
    if (action.startsWith('new:')) {
      const kind = action.slice(4)
      if (c.canOpen && (kind === 'docx' || kind === 'xlsx' || kind === 'pptx')) c.create(kind)
      return
    }
    if (action.startsWith('extra:')) {
      const item = c.extra[Number(action.slice(6))]
      if (item && !item.disabled) item.onClick()
      return
    }
    switch (action) {
      case 'open': {
        if (!c.canOpen) return
        const [file] = await pickFiles(OPEN_ACCEPT, false)
        if (file && opts.current.canOpen) opts.current.open(file)
        return
      }
      case 'rename':
        return c.kind ? c.rename?.() : undefined
      case 'details':
        return c.kind ? c.details?.() : undefined
      case 'about':
        return c.about?.()
      case 'close':
        return c.close?.()
      case 'save':
        return c.kind && c.canSave ? c.save() : undefined
    }
    const ops = c.ops.current
    if (action === 'import') {
      if (!c.canImport || c.kind !== 'xlsx') return
      const [file] = await pickFiles('.csv,.tsv,.tab,.txt', false)
      if (!file || !opts.current.canImport) return
      if (!ops?.importText) throw new Error(t.common.stillLoading)
      await ops.importText(file, fileBase(file.name) || 'Imported')
      return
    }
    if (!c.kind || !c.canDownload) return
    if (action === 'original') return c.downloadOriginal()
    if (action === 'office') return c.office?.()
    if (action === 'picture') return c.picture?.download()
    if (action.startsWith('attachment:')) return c.attachments?.[Number(action.slice(11))]?.download()
    if (!ops) throw new Error(t.common.stillLoading)
    await ops.flush?.()
    if (action === c.source?.action) return c.source.download()
    if (action.startsWith('text:')) {
      const f = TEXT_FORMATS[c.kind].find((x) => 'text:' + x.id === action)
      if (!f) return
      const text = await ops.text(f.id)
      // (a CSV may be in the encoding of the file it was read from: its type names it)
      const said = text instanceof Blob && /charset=/.test(text.type) ? text.type : `${f.mime};charset=utf-8`
      download(new Blob([text], { type: said }), c.base + f.ext)
      return
    }
    if (action === 'print' && ops.print) return ops.print()
    const paper = action === 'pdf' || action === 'print' ? ops.paper : undefined
    if (paper || ((action === 'pdf' || action === 'print' || action === 'html') && ops.printable)) {
      if (!paper) {
        c.notify(action === 'pdf' ? t.file.preparingPdf : t.file.preparing)
        const p = await ops.printable!(action === 'html')
        if (p.notice) c.notify(p.notice)
        if (action === 'html') download(await exportHtml(p, c.base, t), c.base + '.html')
        else await printDocument(p, c.base, t)
        return
      }
      const give = (making.current = new AbortController())
      const said = setTimeout(() => setPreparing(give), SAID_AFTER)
      try {
        const p = await paper(action === 'pdf', c.base, give.signal)
        // the view wrote the PDF file itself
        if (p instanceof Blob) return download(p, c.base + '.pdf')
        if (p.notice) c.notify(p.notice)
        await printDocument(p, c.base, t, give.signal)
      } catch (e) {
        if (!give.signal.aborted) throw e
      } finally {
        clearTimeout(said)
        setPreparing(null)
      }
    }
  }

  const run = (action: string) => {
    const quick = QUICK.test(action)
    if (busyRef.current && !quick) return
    if (!quick) {
      busyRef.current = true
      setBusy(true)
    }
    Promise.resolve()
      .then(() => exec(action))
      .catch((e: Error) => opts.current.notify(e.message || String(e)))
      .finally(() => {
        if (quick) return
        busyRef.current = false
        setBusy(false)
      })
  }

  return { options, busy, run, ...(preparing ? { cancel: () => preparing.abort() } : {}) }
}

export function FileMenu({ actions }: { actions: FileActions }) {
  const t = useStrings()
  if (!actions.options.length) return null
  return <Dropdown title={t.file.menu} label={t.file.menu} className="de-file" options={actions.options} onChange={actions.run} menuWidth={280} disabled={actions.busy} />
}

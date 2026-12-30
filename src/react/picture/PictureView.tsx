import { useEffect, useState } from 'react'
import { pictureUrl, svgImage } from '../../core/svgfile'
import type { DocumentClient } from '../../core/worker/client'
import { useFileOps } from '../common/Slots'
import { formatNumber, langOf, useStrings } from '../strings'

/** what a browser says of a text that is not valid XML, and where; null when it is */
function xmlError(xml: string): { why: string; at?: [line: number, column: number] } | null {
  const error = new DOMParser().parseFromString(xml.replace(/^\uFEFF/, ''), 'image/svg+xml').getElementsByTagName('parsererror')[0]
  if (!error) return null
  // (Chrome and Safari put it between two headings of a page of theirs; the names of elements come with their namespace)
  const said = ((error.querySelector('div') ?? error).textContent ?? '').replace(/\{[^{}\s]*\}/g, '')
  // (Chrome and Safari; Firefox)
  const m = /line (\d+) at column (\d+):\s*([^\n]*)/i.exec(said) ?? /line number (\d+), column (\d+)/i.exec(said)
  const why = (m?.[3] ?? /^XML Parsing Error:\s*([^\n]*)/.exec(said)?.[1] ?? '').trim()
  return { why, ...(m ? { at: [Number(m[1]), Number(m[2])] } : {}) }
}

type Pic = { url: string; w: number; h: number; alt: string } | { error: string }

/**
 * An SVG file: the picture alone, no page around it, scaled down to fit the view and at its own size otherwise.
 * Drawn from the file's text (the Code pane edits it); the document built from it is what Download as Word gives.
 */
export function PictureView({ client }: { client: DocumentClient }) {
  const t = useStrings()
  const [pic, setPic] = useState<Pic | null>(null)
  useEffect(() => {
    let live = true
    let url = ''
    // the document holding the picture is loaded too: Download as Word saves it
    client.call('docx.start').catch(() => {})
    client.call('plain.source').then(
      async (text) => {
        if (!live) return
        try {
          const source = (text as string | null) ?? ''
          const img = svgImage(source)
          // (an <img> says nothing of what is wrong. Where, by the file's own text: its root may have been given a namespace)
          const bad = xmlError(img.svg) && (xmlError(source) ?? xmlError(img.svg))
          if (bad) throw new Error(t.picture.notXml(bad.at?.[0], bad.at?.[1]) + (bad.why ? ` ${bad.why}` : ''))
          url = await pictureUrl(new Blob([img.svg], { type: 'image/svg+xml' }))
          if (live) setPic({ url, w: img.w, h: img.h, alt: img.alt ?? '' })
        } catch (e) {
          if (live) setPic({ error: (e as Error).message })
        }
      },
      (e: Error) => live && setPic({ error: e.message }),
    )
    return () => {
      live = false
      if (url) URL.revokeObjectURL(url)
    }
  }, [client])
  const shown = pic && 'url' in pic ? pic : null
  useFileOps({
    printable: async () => {
      if (!shown) throw new Error(t.picture.notShown)
      return { size: 'auto', margin: '1cm', node: <img src={shown.url} alt={shown.alt} style={{ width: `${shown.w}px`, maxWidth: '100%' }} /> }
    },
    text: async () => ((await client.call('plain.source')) as string | null) ?? '',
    stats: () => (shown ? [[t.picture.size, `${formatNumber(t, Math.round(shown.w))} × ${formatNumber(t, Math.round(shown.h))} px`]] : []),
  })
  if (!pic)
    return (
      <div className="de-center">
        <div className="de-spinner" />
      </div>
    )
  if ('error' in pic)
    return (
      <div className="de-center">
        <div className="de-error" role="alert" lang={langOf(t)}>
          <strong>{t.picture.notDrawn}</strong>
          <div>{pic.error}</div>
        </div>
      </div>
    )
  return (
    <div className="de-scroll de-picture" data-testid="de-picture" tabIndex={0}>
      <img src={pic.url} alt={pic.alt} draggable={false} onError={() => setPic({ error: t.picture.notRead })} style={{ width: `${pic.w}px`, height: `${pic.h}px` }} />
    </div>
  )
}

import { Fragment, useEffect, useState } from 'react'
import { BlobSource } from '../../core/source'
import type { DocumentClient } from '../../core/worker/client'
import { ZipArchive } from '../../core/zip'
import { useStrings, type Strings } from '../strings'
import { DefaultDialog } from '../ui'

const CORE = ['title', 'subject', 'creator', 'keywords', 'description', 'lastModifiedBy', 'created', 'modified'] as const

/** label and value; `true`: the value is text of the document's own, not of the viewer */
export type Detail = [string, string, boolean?]

/** `docProps/core.xml` of a saved Office file; undefined: it has none, or is not one that can be read */
export async function coreXml(file: Blob): Promise<string | undefined> {
  try {
    const zip = await ZipArchive.open(new BlobSource(file))
    return zip.has('docProps/core.xml') ? await zip.text('docProps/core.xml') : undefined
  } catch {
    return undefined
  }
}

/** Core properties (docProps/core.xml) that are set: of the file saved last, else of the one opened. */
async function coreProps(client: DocumentClient, t: Strings, saved: string | undefined): Promise<Detail[]> {
  const xml = saved ?? (await (await client.call('part', 'docProps/core.xml')).text())
  const doc = new DOMParser().parseFromString(xml, 'application/xml')
  const out: Detail[] = []
  for (const tag of CORE) {
    const v = doc.getElementsByTagNameNS('*', tag)[0]?.textContent?.trim()
    if (!v) continue
    const date = tag === 'created' || tag === 'modified' ? new Date(v) : null
    out.push(date && !isNaN(date.getTime()) ? [t.details.core[tag], date.toLocaleString(t.locale)] : [t.details.core[tag], v, true])
  }
  return out
}

export function DetailsDialog(props: { client: DocumentClient; file: Detail[]; stats: Detail[]; saved?: string; onClose: () => void }) {
  const t = useStrings()
  const [core, setCore] = useState<Detail[]>([])
  useEffect(() => {
    let live = true
    coreProps(props.client, t, props.saved).then(
      (c) => live && setCore(c),
      () => {},
    )
    return () => {
      live = false
    }
  }, [props.client, props.saved, t])
  const groups = [props.file, core, props.stats].filter((g) => g.length)
  return (
    <DefaultDialog title={t.details.title} onClose={props.onClose} actions={[{ label: t.common.close, primary: true, onClick: props.onClose }]}>
      <dl className="de-details">
        {groups.map((g, k) => (
          <Fragment key={k}>
            {k > 0 && <div className="de-details-sep" />}
            {g.map(([label, value, own]) => (
              <Fragment key={label}>
                <dt>{label}</dt>
                <dd lang={own ? '' : undefined}>{value}</dd>
              </Fragment>
            ))}
          </Fragment>
        ))}
      </dl>
    </DefaultDialog>
  )
}

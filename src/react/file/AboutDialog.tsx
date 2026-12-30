import { HOMEPAGE, LICENSE, NAME, REPOSITORY, VERSION, reportUrl } from '../../about'
import { useStrings } from '../strings'
import { DefaultDialog } from '../ui'

/** an address as it is read: without its scheme and its last slash */
const shown = (url: string) => url.replace(/^https?:\/\//, '').replace(/\/$/, '')

/** (a new tab; the page it is opened from, whose address may name the document, is not told to the site) */
const link = (href: string, text: string) => (
  <a href={href} target="_blank" rel="noopener noreferrer">
    {text}
  </a>
)

/**
 * File → About: what the viewer is, which build of it this is, and where a problem with it is reported.
 * `format`: the kind of file that is open, which a report starts with.
 */
export function AboutDialog(props: { format?: string; onClose: () => void }) {
  const t = useStrings()
  const agent = typeof navigator === 'undefined' ? '' : navigator.userAgent
  return (
    <DefaultDialog title={t.about.title(NAME)} onClose={props.onClose} actions={[{ label: t.common.close, primary: true, onClick: props.onClose }]}>
      <div className="de-about">
        <div className="de-dialog-note">{t.about.what}</div>
        <dl className="de-details">
          <dt>{t.about.version}</dt>
          <dd>{VERSION}</dd>
          <dt>{t.about.license}</dt>
          <dd>{LICENSE}</dd>
          <dt>{t.about.website}</dt>
          <dd>{link(HOMEPAGE, shown(HOMEPAGE))}</dd>
          <dt>{t.about.source}</dt>
          <dd>{link(REPOSITORY, shown(REPOSITORY))}</dd>
        </dl>
        <div className="de-about-report">
          {link(reportUrl(agent, props.format), t.about.report)}
          <div className="de-dialog-note">{t.about.reportNote}</div>
        </div>
      </div>
    </DefaultDialog>
  )
}

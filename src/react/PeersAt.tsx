import { useMemo, useSyncExternalStore } from 'react'
import { getPeers, subscribePeers } from '../collab/hosts'
import { cssColor } from '../core/color'

/** as many marks as there is room for */
const MOST = 4

/**
 * The collaborators who are on one slide or sheet, a mark in the color of each: `part` names it, `prop` where their
 * presence says theirs. (Asked for as a text: only the place someone comes to or leaves is drawn again.)
 */
export function PeersAt({ client, prop, part }: { client: object; prop: 'slide' | 'sheet'; part: string | undefined }) {
  const here = useSyncExternalStore(
    (fn) => subscribePeers(client, fn),
    () => {
      const at = part ? getPeers(client).filter((p) => (p.presence as Record<string, unknown> | undefined)?.[prop] === part) : []
      return at.length ? JSON.stringify(at.map((p) => [p.site, p.name, p.color])) : ''
    },
    () => '',
  )
  const peers = useMemo(() => (here ? (JSON.parse(here) as [number, string, string][]) : []), [here])
  if (!peers.length) return null
  return (
    <span className="de-peers-at" title={peers.map(([, name]) => name).join(', ')} aria-hidden>
      {peers.slice(0, MOST).map(([site, , color]) => (
        <span key={site} style={{ background: cssColor(color) }} />
      ))}
    </span>
  )
}

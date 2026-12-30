import { createElement, type ReactElement } from 'react'
import type { MNode } from '../../core/math/tex'

/** the declarations of a `style` attribute of our MathML as React takes them (`-webkit-x` is `WebkitX`) */
const styleOf = (css: string) =>
  Object.fromEntries(
    css.split(';').map((d) => {
      const at = d.indexOf(':')
      return [d.slice(0, at).replace(/-([a-z])/g, (_, c: string) => c.toUpperCase()), d.slice(at + 1)]
    }),
  )

/** a MathML tree as elements (React puts them in the MathML namespace under `math`) */
export function mathEl(n: MNode, key?: number): ReactElement {
  const { style, class: names, ...a } = n.a ?? {}
  return createElement(n.t, { key, ...a, ...(names ? { className: names } : {}), ...(style ? { style: styleOf(style) } : {}) }, n.x ?? n.k?.map(mathEl))
}

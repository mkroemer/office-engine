/**
 * The names in XML whose prefix is not declared where they stand (elements, attributes, and the prefixes that
 * mc:Ignorable and Requires list), and those in another namespace than they are meant to be: `x` stands for a name of
 * someone else's (`OTHER`), all others with the prefix `w` or `z` are of WordprocessingML.
 */
export function unbound(xml: string): string[] {
  const out: string[] = []
  const stack: { q: string; ns: Map<string, string> }[] = [{ q: '', ns: new Map([['xml', 'xml']]) }]
  for (const [, close, q, attrs, self] of xml.replace(/<!--[^]*?-->|<\?[^]*?\?>/g, '').matchAll(/<(\/?)([^\s/>]+)((?:"[^"]*"|'[^']*'|[^"'>])*?)(\/?)>/g)) {
    if (close) {
      const open = stack.pop()
      if (open?.q !== q) out.push(`</${q}> for <${open?.q}>`)
      continue
    }
    const ns = new Map(stack[stack.length - 1].ns)
    const names = [...attrs.matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map(([, n, a, b]) => [n, a ?? b] as const)
    if (new Set(names.map(([n]) => n)).size !== names.length) out.push(`<${q}> has an attribute twice`)
    for (const [n, v] of names) if (/^xmlns(:|$)/.test(n)) ns.set(n.slice(6), v)
    const see = (prefix: string, name: string) => {
      const uri = ns.get(prefix)
      const meant = /(^|:)x$/.test(name) ? OTHER : /^[wz]$/.test(prefix) ? WML : uri
      if (uri === undefined || meant !== uri) out.push(name)
    }
    see(q.includes(':') ? q.split(':')[0] : '', q)
    for (const [n, v] of names) {
      if (n.includes(':') && !n.startsWith('xmlns:')) see(n.split(':')[0], n)
      if (/^(\w+:)?(Ignorable|Requires)$/.test(n)) for (const p of v.split(/\s+/).filter(Boolean)) see(p, `${n}="${p}"`)
    }
    if (!self) stack.push({ q, ns })
  }
  return stack.length > 1 ? [...out, `<${stack[stack.length - 1].q}> not closed`] : out
}

export const OTHER = 'urn:other'
const WML = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

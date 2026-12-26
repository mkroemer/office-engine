type RangeSet = Set<Range>

/**
 * Shows `next` under the CSS Custom Highlight `name` in place of `prev`, the ranges this viewer showed before; returns `next`.
 * The registry is one per page and the names are fixed by the style sheet: viewers share an entry, each adding and removing its own ranges.
 */
export function swapHighlight(name: string, prev: readonly Range[], next: readonly Range[]): readonly Range[] {
  const H = (globalThis as unknown as { Highlight?: new () => RangeSet }).Highlight
  const reg = (globalThis.CSS as unknown as { highlights?: Map<string, RangeSet> } | undefined)?.highlights
  if (!H || !reg) return next
  const shown = reg.get(name) ?? new H()
  for (const r of prev) shown.delete(r)
  for (const r of next) shown.add(r)
  if (!shown.size) reg.delete(name)
  else if (reg.get(name) !== shown) reg.set(name, shown)
  return next
}

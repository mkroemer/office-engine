/** The toggle properties of a run (ECMA-376 Part 1, 17.7.3) by their WordprocessingML names; double strikethrough is not one. */
export const TOGGLES = ['b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'outline', 'shadow', 'emboss', 'imprint', 'vanish'] as const

/**
 * What text has from a style over what the styles before it give it (`base`, complete): a paragraph style over the table's,
 * a character style over both. A toggle property the style sets where it is on already is off again, so an emphasized
 * word of an italic paragraph stands out; one the document defaults (`doc`) set stays on.
 * Direct formatting comes after this and sets the value itself.
 */
export function overStyles<T extends object>(base: T, style: Partial<T> | undefined, doc: Partial<T>, keys: readonly string[] = TOGGLES): T {
  const out = { ...base, ...style } as Record<string, unknown>
  const [b, c, d] = [base, style ?? {}, doc] as Record<string, unknown>[]
  for (const k of keys) if (c[k] === true && b[k] === true && !d[k]) out[k] = false
  return out as T
}

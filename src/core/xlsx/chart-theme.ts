/** The theme a chart part is drawn in: its own where it carries one (`themeOverride`, "keep source formatting") */
import { relOfType, type OpcPackage } from '../opc'
import { overrideTheme, type Theme } from '../theme'

/**
 * Never fails: an override that cannot be read (a broken relationships or theme part) costs the chart its own colors,
 * not the document, sheet or slide that shows it, so it is drawn in `theme`. So is one that is missing or outside the
 * package.
 */
export async function chartTheme(pkg: OpcPackage, part: string, theme: Theme): Promise<Theme> {
  try {
    const rel = relOfType(await pkg.rels(part), 'themeOverride')
    return rel && !rel.external && pkg.has(rel.target) ? overrideTheme(theme, await pkg.xml(rel.target)) : theme
  } catch (e) {
    console.warn('[office-engine] chart theme override not read:', (e as Error).message)
    return theme
  }
}

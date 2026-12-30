/**
 * What the library says of itself (File → About): its name, the version of the build, where it lives and where a
 * problem is reported. The addresses are those of package.json (`homepage`, `repository`, `bugs`), which
 * test/about.test.tsx holds them to.
 */

// set by the build (scripts/build-info.ts, the `define` of the Vite configs); code run as it is has none
declare const __OE_VERSION__: string | undefined

export const NAME = 'Office Engine'

/**
 * The version of this build. A build of a release has the release's ("0.25.0"). Any other build (a checkout, the
 * playground of the main branch) says that it is none, with the commit it was made from where the build knew it:
 * "0.0.0-dev+1a2b3c4".
 */
export const VERSION: string = typeof __OE_VERSION__ === 'string' ? __OE_VERSION__ : '0.0.0-dev'

export const LICENSE = 'MIT'
export const HOMEPAGE = 'https://p10node.github.io/office-engine/'
export const REPOSITORY = 'https://github.com/p10node/office-engine'
export const ISSUES = 'https://github.com/p10node/office-engine/issues'

/**
 * The address of a new issue, its text started with what a report needs and its writer would have to look up: the
 * version and the browser, and `format`, the kind of file that is open. Nothing of the document is in it, not its name
 * either.
 */
export function reportUrl(agent: string, format?: string): string {
  const body = [
    '<!-- What happened, and what did you expect? A file that shows the problem helps most, if it holds nothing private. -->',
    '',
    '',
    '---',
    `${NAME} ${VERSION}`,
    ...(format ? [`File: ${format}`] : []),
    `Browser: ${agent}`,
  ].join('\n')
  return `${ISSUES}/new?body=${encodeURIComponent(body)}`
}

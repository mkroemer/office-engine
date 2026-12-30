import { execFileSync } from 'node:child_process'
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'

// What a build says of itself in File → About (src/about.ts), as Vite `define` constants.
//
// package.json's "version" is the release's only on a release branch: the release workflow sets it there and tags
// that commit, and main keeps the number it started with. So the version is taken from package.json only when the
// commit being built carries the tag of that version; any other build is "0.0.0-dev" with its commit, which names
// it better than a number that is not its own.

/** the version of a build made of the sources in `root` (the repository's), as they are now */
export function buildVersion(root = resolve(import.meta.dirname, '..')): string {
  /** the output of a git command there; null where there is no git, no repository or no commit */
  const git = (...args: string[]): string | null => {
    try {
      return execFileSync('git', args, { cwd: root, encoding: 'utf8', stdio: ['ignore', 'pipe', 'ignore'] }).trim()
    } catch {
      return null
    }
  }
  const { version } = JSON.parse(readFileSync(resolve(root, 'package.json'), 'utf8')) as { version: string }
  // (sources copied into another repository are not at that repository's commit, nor under its tags)
  if (git('rev-parse', '--show-prefix') !== '') return '0.0.0-dev'
  if (git('tag', '--points-at', 'HEAD')?.split('\n').includes(`v${version}`)) return version
  const commit = git('rev-parse', '--short=7', 'HEAD')
  return commit ? `0.0.0-dev+${commit}` : '0.0.0-dev'
}

/** the `define` of a Vite config whose bundle holds src/about.ts */
export const buildInfo = (): Record<string, string> => ({ __OE_VERSION__: JSON.stringify(buildVersion()) })

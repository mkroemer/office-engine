/**
 * File → About: what the library says of itself is what package.json says, the version of a build is a release's only
 * for the commit that release was tagged at, and a report is started with the version and the browser, nothing else.
 */
import { afterAll, describe, expect, test } from 'bun:test'
import { execFileSync } from 'node:child_process'
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { renderToStaticMarkup } from 'react-dom/server'
import pkg from '../package.json'
import { buildVersion } from '../scripts/build-info'
import { HOMEPAGE, ISSUES, LICENSE, NAME, REPOSITORY, VERSION, reportUrl } from '../src/about'
import { de } from '../src/locales/de'
import { zhCn } from '../src/locales/zh-cn'
import { AboutDialog } from '../src/react/file/AboutDialog'
import { StringsProvider } from '../src/react/strings'

describe('what the library says of itself', () => {
  test('the addresses and the license are package.json’s', () => {
    expect(HOMEPAGE).toBe(pkg.homepage)
    expect(`git+${REPOSITORY}.git`).toBe(pkg.repository.url)
    expect(ISSUES).toBe(pkg.bugs.url)
    expect(LICENSE).toBe(pkg.license)
  })

  test('code run as it is, not built, is a development build', () => {
    expect(VERSION).toBe('0.0.0-dev')
  })
})

describe('the version of a build', () => {
  const dir = mkdtempSync(join(tmpdir(), 'oe-about-'))
  afterAll(() => rmSync(dir, { recursive: true, force: true }))
  const git = (cwd: string, ...args: string[]) =>
    execFileSync('git', ['-c', 'user.name=t', '-c', 'user.email=t@example.com', '-c', 'commit.gpgsign=false', '-c', 'tag.gpgsign=false', ...args], { cwd, encoding: 'utf8', stdio: ['ignore', 'pipe', 'ignore'] }).trim()
  const sources = (at: string, version: string) => {
    mkdirSync(at, { recursive: true })
    writeFileSync(join(at, 'package.json'), JSON.stringify({ version }))
  }

  test('sources that are no repository', () => {
    const at = join(dir, 'plain')
    sources(at, '1.2.3')
    expect(buildVersion(at)).toBe('0.0.0-dev')
  })

  test('a commit is a release only under the tag of package.json’s version', () => {
    const at = join(dir, 'repo')
    sources(at, '1.2.3')
    git(at, 'init', '-q')
    expect(buildVersion(at)).toBe('0.0.0-dev')
    git(at, 'add', '.')
    git(at, 'commit', '-q', '-m', 'one')
    const dev = `0.0.0-dev+${git(at, 'rev-parse', '--short=7', 'HEAD')}`
    expect(buildVersion(at)).toBe(dev)
    // (the tag of another version: main carries an old one)
    git(at, 'tag', 'v1.0.0')
    expect(buildVersion(at)).toBe(dev)
    // (an annotated tag, as the release workflow makes it)
    git(at, 'tag', '-a', 'v1.2.3', '-m', 'v1.2.3')
    expect(buildVersion(at)).toBe('1.2.3')
    // the commit after the release is not the release
    writeFileSync(join(at, 'more.txt'), 'x')
    git(at, 'add', '.')
    git(at, 'commit', '-q', '-m', 'two')
    expect(buildVersion(at)).toBe(`0.0.0-dev+${git(at, 'rev-parse', '--short=7', 'HEAD')}`)
    // sources copied into the repository of something else: neither its tags nor its commit are theirs
    git(at, 'tag', 'v4.5.6')
    sources(join(at, 'vendor', 'engine'), '4.5.6')
    expect(buildVersion(join(at, 'vendor', 'engine'))).toBe('0.0.0-dev')
  })
})

describe('a report', () => {
  test('starts with the version, the kind of file and the browser', () => {
    const url = new URL(reportUrl('Mozilla/5.0 (X11; Linux x86_64) Firefox/140.0', 'doc, shown as docx'))
    expect(url.origin + url.pathname).toBe(`${ISSUES}/new`)
    expect([...url.searchParams.keys()]).toEqual(['body'])
    const lines = url.searchParams.get('body')!.split('\n')
    expect(lines.slice(-4)).toEqual(['---', `${NAME} ${VERSION}`, 'File: doc, shown as docx', 'Browser: Mozilla/5.0 (X11; Linux x86_64) Firefox/140.0'])
    // (room to write in, above what is filled in)
    expect(lines.slice(1, 3)).toEqual(['', ''])
  })

  test('without a document it names no file', () => {
    const body = new URL(reportUrl('Browser/1')).searchParams.get('body')!
    expect(body).not.toContain('File:')
    expect(body.split('\n').slice(-2)).toEqual([`${NAME} ${VERSION}`, 'Browser: Browser/1'])
  })
})

describe('the dialog', () => {
  const html = (strings?: typeof de) =>
    renderToStaticMarkup(
      <StringsProvider strings={strings}>
        <AboutDialog format="xlsx" onClose={() => {}} />
      </StringsProvider>,
    )

  test('names the library, its version and license, and links to its site, its source and a new issue', () => {
    const out = html()
    expect(out).toContain('aria-label="About Office Engine"')
    expect(out).toContain(`<dt>Version</dt><dd>${VERSION}</dd>`)
    expect(out).toContain('<dt>License</dt><dd>MIT</dd>')
    expect(out).toContain(`<a href="${HOMEPAGE}" target="_blank" rel="noopener noreferrer">p10node.github.io/office-engine</a>`)
    expect(out).toContain(`<a href="${REPOSITORY}" target="_blank" rel="noopener noreferrer">github.com/p10node/office-engine</a>`)
    const report = /<a href="([^"]+)"[^>]*>Report a problem<\/a>/.exec(out)![1].replaceAll('&amp;', '&')
    expect(report.startsWith(`${ISSUES}/new?body=`)).toBe(true)
    expect(decodeURIComponent(report)).toContain('File: xlsx')
    expect(out).toContain('>Close</button>')
  })

  test('in German and Chinese', () => {
    const [d, z] = [html(de), html(zhCn)]
    expect(d).toContain('aria-label="Über Office Engine"')
    expect(d).toContain('<dt>Lizenz</dt>')
    expect(d).toContain('>Problem melden</a>')
    expect(d).not.toContain('Report a problem')
    expect(z).toContain('aria-label="关于 Office Engine"')
    expect(z).toContain('<dt>许可证</dt>')
    expect(z).toContain('>报告问题</a>')
    expect(z).not.toContain('Report a problem')
  })
})

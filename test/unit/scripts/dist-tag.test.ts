import { spawnSync } from 'node:child_process'
import { distTag } from '../../../scripts/dist-tag.mjs'

describe('distTag (spec §13)', () => {
  it.each([
    ['2.0.0-alpha.0', 'latest'],
    ['2.0.0-beta.3', 'latest'],
    ['2.0.0', 'latest'],
    ['2.1.0-beta.0', 'next'],
    ['2.0.1', 'latest'],
    ['3.0.0-rc.1', 'next'],
  ])('%s → %s', (v, t) => expect(distTag(v)).toBe(t))

  it.each([
    // A prerelease of any version after 2.0.0, a patch included, is `next`.
    ['2.0.1-beta.0', 'next'],
    ['10.0.0-alpha.0', 'next'],
    // A prerelease that sorts before 2.0.0 is `latest`.
    ['1.9.9-rc.0', 'latest'],
    // Build metadata plays no part.
    ['2.0.0-rc.1+build.7', 'latest'],
    ['2.1.0+build.7', 'latest'],
  ])('%s → %s', (v, t) => expect(distTag(v)).toBe(t))

  // The release workflow needs the exact version it publishes: a release type or a malformed version stops it.
  it.each(['', 'patch', 'prerelease', 'v2.0.0', '2.0', '2.0.0-', '02.0.0', '2.0.0-01', ' 2.0.0', '2.0.0\n'])(
    'rejects %j',
    (v) => expect(() => distTag(v)).toThrow(/^Not a semver version: /),
  )
})

describe('the command', () => {
  const run = (...args: string[]): [number | null, string, string] => {
    const r = spawnSync(process.execPath, ['scripts/dist-tag.mjs', ...args], { encoding: 'utf8' })
    return [r.status, r.stdout, r.stderr]
  }
  it('prints the dist-tag of a version', () => {
    expect(run('2.5.0')).toEqual([0, 'latest\n', ''])
    expect(run('2.7.0-next.0')).toEqual([0, 'next\n', ''])
  })
  it('exits 2 for anything but one exact version', () => {
    expect(run('patch')).toEqual([2, '', 'Not a semver version: "patch"\n'])
    expect(run()).toEqual([2, '', 'usage: node scripts/dist-tag.mjs <version>\n'])
    expect(run('2.5.0', '2.6.0')).toEqual([2, '', 'usage: node scripts/dist-tag.mjs <version>\n'])
  })
})

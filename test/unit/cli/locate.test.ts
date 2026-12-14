import { resolve, win32 } from 'node:path'
import { type LocateFs, locateSoffice } from '../../../src/cli/locate.ts'

const fsWith = (files: string[]): LocateFs => ({ isExecutable: async (p) => files.includes(p) })
it('finds a bare name on PATH, skipping empty, relative and /snap/ entries', async () => {
  const files = ['/snap/bin/soffice', 'rel/soffice', '/b/soffice']
  expect(await locateSoffice('soffice', { PATH: '/snap/bin::rel:/a:/b' }, 'linux', fsWith(files))).toBe('/b/soffice')
  expect(await locateSoffice('soffice', { Path: 'C:\\A;C:\\B' }, 'win32', fsWith(['C:\\B\\soffice.exe']))).toBe(
    'C:\\B\\soffice.exe',
  )
})
it('resolves a path with a separator against the working directory', async () => {
  expect(await locateSoffice('./bin/soffice', {}, 'linux', fsWith([resolve('./bin/soffice')]))).toBe(
    resolve('./bin/soffice'),
  )
  expect(await locateSoffice('/opt/lo/soffice', { PATH: '/opt/lo' }, 'linux', fsWith(['/opt/lo/soffice']))).toBe(
    '/opt/lo/soffice',
  )
})
it('is undefined when nothing executable is there', async () => {
  expect(await locateSoffice('soffice', { PATH: '/a' }, 'linux', fsWith([]))).toBeUndefined()
  expect(await locateSoffice('/x/soffice', { PATH: '/x' }, 'linux', fsWith([]))).toBeUndefined()
})

// Beyond the brief: the PATH cases of test/unit/libreoffice/find.test.ts, whose rules src/cli/locate.ts repeats
// (findSoffice is not public, and the CLI may not import it from src/libreoffice/find).

describe('the PATH rules of findSoffice', () => {
  it('takes the first PATH directory that holds the name, in PATH order', async () => {
    const fs = fsWith(['/a/soffice', '/b/soffice'])
    expect(await locateSoffice('soffice', { PATH: '/b:/a' }, 'linux', fs)).toBe('/b/soffice')
    expect(await locateSoffice('lo', { PATH: '/a:/b' }, 'linux', fsWith(['/b/lo']))).toBe('/b/lo')
  })
  it('skips an empty PATH entry: the working directory is never searched', async () => {
    expect(await locateSoffice('soffice', { PATH: ':/a' }, 'linux', fsWith([resolve('soffice')]))).toBeUndefined()
    expect(await locateSoffice('soffice', {}, 'linux', fsWith([resolve('soffice')]))).toBeUndefined()
    expect(await locateSoffice('soffice', { PATH: '' }, 'linux', fsWith([resolve('soffice')]))).toBeUndefined()
  })
  it('skips relative PATH entries and entries under /snap/ (Review Focus 4)', async () => {
    const files = ['bin/soffice', './bin/soffice', '/snap/bin/soffice', '/snap/libreoffice/current/soffice']
    const env = { PATH: 'bin:./bin:/snap/bin:/snap/libreoffice/current' }
    expect(await locateSoffice('soffice', env, 'linux', fsWith(files))).toBeUndefined()
    expect(await locateSoffice('soffice', { PATH: '/snap/bin:/usr/bin' }, 'linux', fsWith(['/usr/bin/soffice']))).toBe(
      '/usr/bin/soffice',
    )
  })
  it('POSIX: only / separates, so a backslash is part of a bare name', async () => {
    expect(await locateSoffice('lo\\soffice', { PATH: '/a' }, 'darwin', fsWith(['/a/lo\\soffice']))).toBe(
      '/a/lo\\soffice',
    )
  })
  it('win32: PATH before Path, entries separated by ;, a relative entry skipped', async () => {
    const fs = fsWith(['C:\\A\\soffice.exe', 'C:\\B\\soffice.exe', 'rel\\soffice.exe'])
    expect(await locateSoffice('soffice', { PATH: 'C:\\B', Path: 'C:\\A' }, 'win32', fs)).toBe('C:\\B\\soffice.exe')
    expect(await locateSoffice('soffice', { Path: ';rel;C:\\A' }, 'win32', fs)).toBe('C:\\A\\soffice.exe')
    // ':' is no separator on win32: 'C:\A:C:\B' is one (odd) entry.
    expect(await locateSoffice('soffice', { PATH: 'C:\\A:C:\\B' }, 'win32', fs)).toBeUndefined()
  })
  it('win32: the name itself, then <name>.exe when the name has no extension', async () => {
    expect(await locateSoffice('soffice', { Path: 'C:\\A' }, 'win32', fsWith(['C:\\A\\soffice']))).toBe(
      'C:\\A\\soffice',
    )
    expect(await locateSoffice('soffice.com', { Path: 'C:\\A' }, 'win32', fsWith(['C:\\A\\soffice.com.exe']))).toBe(
      undefined,
    )
    expect(await locateSoffice('soffice.exe', { Path: 'C:\\A' }, 'win32', fsWith(['C:\\A\\soffice.exe']))).toBe(
      'C:\\A\\soffice.exe',
    )
  })
  it('win32: / and \\ both separate, and the path is resolved with win32 rules', async () => {
    const abs = 'C:\\Program Files\\LibreOffice\\program\\soffice.exe'
    expect(await locateSoffice(abs, {}, 'win32', fsWith([abs]))).toBe(abs)
    expect(await locateSoffice('C:/Program Files/LibreOffice/program/soffice.exe', {}, 'win32', fsWith([abs]))).toBe(
      abs,
    )
    expect(
      await locateSoffice('lo\\soffice.exe', { Path: 'C:\\lo' }, 'win32', fsWith([win32.resolve('lo\\soffice.exe')])),
    ).toBe(win32.resolve('lo\\soffice.exe'))
  })
})

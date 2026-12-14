import { posix } from 'node:path'
import { type FindFs, findLibreOffice, findSoffice } from '../../../src/libreoffice/find.ts'
import { FAKE_SOFFICE } from '../../helpers/libreoffice.ts'

const fsWith = (files: string[], dirs: Record<string, string[]> = {}): FindFs => ({
  isExecutable: async (p) => files.includes(p),
  list: async (d) => dirs[d] ?? [],
})

describe('findSoffice', () => {
  it('takes JS_OFFICEPARSER_SOFFICE first, and falls through one that is not executable', async () => {
    const env = { JS_OFFICEPARSER_SOFFICE: '/x/soffice', PATH: '/usr/bin' }
    expect(await findSoffice(env, 'linux', fsWith(['/x/soffice', '/usr/bin/soffice']))).toBe('/x/soffice')
    expect(await findSoffice(env, 'linux', fsWith(['/usr/bin/soffice']))).toBe('/usr/bin/soffice')
  })
  it('resolves a relative JS_OFFICEPARSER_SOFFICE against the working directory and returns the absolute path', async () => {
    const abs = posix.join(process.cwd(), 'rel', 'soffice')
    const env = { JS_OFFICEPARSER_SOFFICE: 'rel/soffice' }
    expect(await findSoffice(env, 'linux', fsWith([abs]))).toBe(abs)
  })
  it('searches PATH for soffice in every directory before libreoffice', async () => {
    expect(await findSoffice({ PATH: '/a:/b' }, 'linux', fsWith(['/b/soffice', '/a/libreoffice']))).toBe('/b/soffice')
  })
  it('skips PATH entries under /snap/ and relative ones (Review Focus 4)', async () => {
    const files = ['/snap/bin/soffice', 'bin/soffice', '/usr/local/bin/libreoffice']
    expect(await findSoffice({ PATH: '/snap/bin::bin:/usr/local/bin' }, 'linux', fsWith(files))).toBe(
      '/usr/local/bin/libreoffice',
    )
  })
  it('darwin: the app bundle', async () => {
    const app = '/Applications/LibreOffice.app/Contents/MacOS/soffice'
    expect(await findSoffice({ PATH: '/usr/bin' }, 'darwin', fsWith([app]))).toBe(app)
  })
  it('linux: /usr/bin, then the newest /opt/libreoffice*/program/soffice', async () => {
    const fs = fsWith(['/opt/libreoffice24.2/program/soffice', '/opt/libreoffice26.8/program/soffice'], {
      '/opt': ['libreoffice24.2', 'libreoffice26.8', 'other'],
    })
    expect(await findSoffice({}, 'linux', fs)).toBe('/opt/libreoffice26.8/program/soffice')
    expect(
      await findSoffice(
        {},
        'linux',
        fsWith(['/usr/bin/libreoffice', '/opt/libreoffice26.8/program/soffice'], { '/opt': ['libreoffice26.8'] }),
      ),
    ).toBe('/usr/bin/libreoffice')
  })
  it('win32: soffice.exe on a ;-separated Path, then Program Files', async () => {
    const env = {
      Path: 'C:\\A;C:\\B',
      ProgramFiles: 'C:\\Program Files',
      'ProgramFiles(x86)': 'C:\\Program Files (x86)',
    }
    expect(await findSoffice(env, 'win32', fsWith(['C:\\B\\soffice.exe']))).toBe('C:\\B\\soffice.exe')
    const pf = 'C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe'
    expect(await findSoffice(env, 'win32', fsWith([pf]))).toBe(pf)
  })
  it('is undefined when nothing is found', async () => {
    expect(await findSoffice({ PATH: '/usr/bin' }, 'linux', fsWith([]))).toBeUndefined()
  })
})

describe('findLibreOffice', () => {
  it('reads process.env and the real file system', async () => {
    vi.stubEnv('JS_OFFICEPARSER_SOFFICE', FAKE_SOFFICE)
    expect(await findLibreOffice()).toBe(FAKE_SOFFICE)
  })
})

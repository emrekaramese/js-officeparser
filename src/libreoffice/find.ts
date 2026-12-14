import { constants } from 'node:fs'
import { access, readdir, stat } from 'node:fs/promises'
import { posix, win32 } from 'node:path'

// This file is imported directly by scripts/gen-fixtures.mjs through Node's type stripping: it makes no relative
// value import and uses only erasable TypeScript syntax (no enum, parameter properties, namespace or `import x =`).

/** The two file-system questions the search asks; tests replace it. */
export interface FindFs {
  isExecutable(path: string): Promise<boolean>
  list(dir: string): Promise<string[]>
}

const nodeFs: FindFs = {
  async isExecutable(path: string): Promise<boolean> {
    try {
      if (!(await stat(path)).isFile()) return false
      await access(path, constants.X_OK)
      return true
    } catch {
      return false
    }
  },
  async list(dir: string): Promise<string[]> {
    try {
      return await readdir(dir)
    } catch {
      return []
    }
  },
}

/** The first executable soffice: JS_OFFICEPARSER_SOFFICE, then PATH, then the platform's usual install paths. */
export async function findSoffice(
  env: Readonly<Record<string, string | undefined>>,
  platform: string,
  fs: FindFs,
): Promise<string | undefined> {
  const win = platform === 'win32'
  const p = win ? win32 : posix
  const candidates: string[] = []

  const fromEnv = env.JS_OFFICEPARSER_SOFFICE
  // A relative value is resolved now: the conversion runs with its own working directory, where it would not be found.
  if (fromEnv !== undefined && fromEnv !== '')
    candidates.push(p.isAbsolute(fromEnv) ? fromEnv : p.resolve(process.cwd(), fromEnv))

  const pathValue = win ? (env.PATH ?? env.Path) : env.PATH
  const dirs = (pathValue ?? '')
    .split(win ? ';' : ':')
    .filter((d) => d !== '' && p.isAbsolute(d) && !d.startsWith('/snap/'))
  const names = win ? ['soffice.exe', 'libreoffice.exe'] : ['soffice', 'libreoffice']
  for (const name of names) for (const d of dirs) candidates.push(p.join(d, name))

  if (platform === 'darwin') {
    candidates.push('/Applications/LibreOffice.app/Contents/MacOS/soffice')
  } else if (win) {
    for (const key of ['ProgramFiles', 'ProgramFiles(x86)']) {
      const root = env[key]
      if (root !== undefined && root !== '') candidates.push(p.join(root, 'LibreOffice', 'program', 'soffice.exe'))
    }
  } else {
    candidates.push('/usr/bin/soffice', '/usr/bin/libreoffice')
  }

  for (const c of candidates) if (await fs.isExecutable(c)) return c

  if (platform !== 'darwin' && !win) {
    const found = (await fs.list('/opt'))
      .filter((n) => n.startsWith('libreoffice'))
      .sort((a, b) => b.localeCompare(a, undefined, { numeric: true }))
    for (const n of found) {
      const c = p.join('/opt', n, 'program', 'soffice')
      if (await fs.isExecutable(c)) return c
    }
  }
  return undefined
}

/** options.path is not consulted here: env JS_OFFICEPARSER_SOFFICE, then PATH (soffice, libreoffice), then the
 *  platform's usual install paths. */
export function findLibreOffice(): Promise<string | undefined> {
  return findSoffice(process.env, process.platform, nodeFs)
}

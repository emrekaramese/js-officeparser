import { posix, win32 } from 'node:path'

// --libreoffice=<path>: the soffice the user names. libreOffice({ path: 'soffice' }) would find a bare name on PATH, so
// the CLI looks it up the same way rather than report "not found at soffice". The PATH rules are findSoffice's
// (src/libreoffice/find.ts), repeated here: the CLI may import only the public src/libreoffice entry, which does not
// export them.

/** The file-system question the lookup asks; src/cli.ts answers it with the real file system, tests with a fake. */
export interface LocateFs {
  isExecutable(path: string): Promise<boolean>
}

/**
 * The executable `path` names, or undefined. A path with a separator (`/`; on win32 also `\`) is resolved against the
 * working directory. A bare name is looked up in the PATH directories (win32: `PATH`, else `Path`, split at `;`, and
 * `<name>.exe` too when the name has no extension); empty, relative and `/snap/` entries are skipped, as findSoffice
 * skips them (Review Focus 4).
 */
export async function locateSoffice(
  path: string,
  env: Readonly<Record<string, string | undefined>>,
  platform: string,
  fs: LocateFs,
): Promise<string | undefined> {
  const win = platform === 'win32'
  const p = win ? win32 : posix
  if (win ? /[\\/]/.test(path) : path.includes('/')) {
    const full = p.resolve(path)
    return (await fs.isExecutable(full)) ? full : undefined
  }
  const dirs = ((win ? (env.PATH ?? env.Path) : env.PATH) ?? '')
    .split(win ? ';' : ':')
    .filter((d) => d !== '' && p.isAbsolute(d) && !d.startsWith('/snap/'))
  const names = win && p.extname(path) === '' ? [path, `${path}.exe`] : [path]
  for (const d of dirs) {
    for (const name of names) {
      const candidate = p.join(d, name)
      if (await fs.isExecutable(candidate)) return candidate
    }
  }
  return undefined
}

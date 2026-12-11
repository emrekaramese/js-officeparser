import { readFile } from 'node:fs/promises'

/**
 * The npm package version, for --version: the `version` field of the package.json one directory above `entry`, the URL
 * of the running bin. The bin is dist/cli.js in the published package, whose tarball always holds package.json at its
 * root, and src/cli.ts in this repository; both sit one level below package.json. Read at run time rather than fixed at
 * build time, so the version printed is always that of the package.json shipped beside dist/.
 */
export async function packageVersion(entry: string | URL): Promise<string> {
  const { version } = JSON.parse(await readFile(new URL('../package.json', entry), 'utf8')) as { version: string }
  return version
}

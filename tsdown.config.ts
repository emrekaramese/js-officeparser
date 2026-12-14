import { fileURLToPath } from 'node:url'
import { defineConfig } from 'tsdown'

/** The root entry point. The CLI build leaves it out and imports the built dist/index.js instead. */
const ROOT_ENTRY = fileURLToPath(new URL('src/index.ts', import.meta.url))

export default defineConfig([
  {
    entry: { index: 'src/index.ts', docx: 'src/docx.ts', pptx: 'src/pptx.ts', xlsx: 'src/xlsx.ts' },
    format: ['esm', 'cjs'],
    platform: 'neutral',
    target: 'es2022',
    dts: true,
    clean: true,
  },
  {
    entry: { cli: 'src/cli.ts' },
    format: ['esm'],
    platform: 'node',
    target: 'node22',
    dts: false,
    fixedExtension: false,
    plugins: [
      {
        // dist/cli.js sits beside dist/index.js, so it imports that rather than bundling a second copy of the core.
        name: 'cli-imports-built-root',
        async resolveId(source, importer, options) {
          if (importer === undefined) return null
          const resolved = await this.resolve(source, importer, { ...options, skipSelf: true })
          return resolved?.id === ROOT_ENTRY ? { id: './index.js', external: true } : null
        },
      },
    ],
  },
  {
    // Node-only entry point (js-officeparser/libreoffice): ESM, CJS and both type files, apart from the CLI build.
    entry: { libreoffice: 'src/libreoffice.ts' },
    format: ['esm', 'cjs'],
    platform: 'node',
    target: 'node22',
    dts: true,
    fixedExtension: false,
    tsconfig: 'tsconfig.libreoffice.json',
  },
])

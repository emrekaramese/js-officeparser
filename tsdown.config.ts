import { fileURLToPath } from 'node:url'
import { defineConfig } from 'tsdown'

/** The root entry point. The CLI build leaves it out and imports the built dist/index.js instead. */
const ROOT_ENTRY = fileURLToPath(new URL('src/index.ts', import.meta.url))
/** The libreoffice entry point. The CLI build leaves it out too and imports the built dist/libreoffice.js. */
const LIBREOFFICE_ENTRY = fileURLToPath(new URL('src/libreoffice.ts', import.meta.url))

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
        // dist/cli.js sits beside dist/index.js and dist/libreoffice.js, so it imports them rather than bundling a
        // second copy of the core or of the converter.
        name: 'cli-imports-built-entries',
        async resolveId(source, importer, options) {
          if (importer === undefined) return null
          const resolved = await this.resolve(source, importer, { ...options, skipSelf: true })
          if (resolved?.id === ROOT_ENTRY) return { id: './index.js', external: true }
          if (resolved?.id === LIBREOFFICE_ENTRY) return { id: './libreoffice.js', external: true }
          return null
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
  {
    // One minified ES module of the root entry point, for a <script type="module"> or a CDN URL: no chunk beside it.
    entry: { 'js-officeparser.min': 'src/index.ts' },
    format: ['esm'],
    platform: 'neutral',
    target: 'es2022',
    dts: false,
    minify: true,
  },
])

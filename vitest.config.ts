import { defineConfig } from 'vitest/config'

export default defineConfig({
  test: {
    globals: true,
    include: ['test/**/*.test.ts'],
    exclude: ['test/smoke/**', 'test/corpus/files/**', 'test/budget/**'],
    testTimeout: 20_000,
    unstubEnvs: true,
  },
})

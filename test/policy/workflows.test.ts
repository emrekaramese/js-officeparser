import { readFileSync } from 'node:fs'

const nightly = readFileSync('.github/workflows/nightly.yml', 'utf8')
it('runs the long fuzz every night with 20,000 runs (roadmap §9.5, G2)', () => {
  expect(nightly).toMatch(/^on:\n {2}schedule:\n {4}- cron: '[^']+'\n {2}workflow_dispatch:$/m)
  expect(nightly).toMatch(/^permissions:\n {2}contents: read$/m)
  expect(nightly).toContain('persist-credentials: false')
  expect(nightly).toMatch(
    /- run: pnpm test:fuzz --testTimeout=3600000\n {8}env:\n {10}JS_OFFICEPARSER_FUZZ_RUNS: '20000'/,
  )
})

it('runs the oracle against a real LibreOffice on Ubuntu (roadmap §9.6)', () => {
  const ci = readFileSync('.github/workflows/ci.yml', 'utf8')
  const job = ci.split(/^ {2}(?=\S)/m).find((s) => s.startsWith('libreoffice:'))
  expect(job).toContain(
    'sudo apt-get install --yes --no-install-recommends libreoffice-writer libreoffice-calc libreoffice-impress',
  )
  expect(job).toContain('- run: soffice --version')
  expect(job).toContain('- run: pnpm test:oracle')
  expect(job).toContain('persist-credentials: false')
})

import { readdirSync, readFileSync } from 'node:fs'

/** The text of every job of a workflow, by its name. */
function jobsOf(file: string): Map<string, string> {
  const yaml = readFileSync(`.github/workflows/${file}`, 'utf8')
  const jobs = new Map<string, string>()
  for (const chunk of yaml.slice(yaml.indexOf('\njobs:\n')).split(/^ {2}(?=\S)/m)) {
    const name = /^([\w-]+):\n/.exec(chunk)?.[1]
    if (name !== undefined) jobs.set(name, chunk)
  }
  return jobs
}
/** Whether `parts` occur in `text` in this order. */
function inOrder(text: string, parts: readonly string[]): boolean {
  let at = 0
  for (const part of parts) {
    const found = text.indexOf(part, at)
    if (found === -1) return false
    at = found + part.length
  }
  return true
}

const nightly = readFileSync('.github/workflows/nightly.yml', 'utf8')
it('runs the long fuzz every night with 20,000 runs, and reports a failed night (roadmap §9.5, G2; TEST-22)', () => {
  expect(nightly).toMatch(/^on:\n {2}schedule:\n {4}- cron: '[^']+'\n {2}workflow_dispatch:$/m)
  expect(nightly).toMatch(/^permissions:\n {2}contents: read$/m)
  expect(nightly).toContain('persist-credentials: false')
  const fuzz = jobsOf('nightly.yml').get('fuzz') ?? ''
  expect(fuzz).toMatch(/^ {4}permissions:\n {6}contents: read\n {6}issues: write$/m)
  expect(
    inOrder(fuzz, [
      "- run: pnpm test:fuzz --testTimeout=3600000 --reporter=default --reporter=junit --outputFile.junit=.tmp/fuzz/junit.xml\n        env:\n          JS_OFFICEPARSER_FUZZ_RUNS: '20000'\n        timeout-minutes: 100\n",
      '- if: failure()\n        uses: actions/upload-artifact@v7\n',
      'path: .tmp/fuzz\n',
      'include-hidden-files: true\n',
      '- if: failure()\n        run: node scripts/nightly-report.mjs\n',
      'GH_TOKEN:',
      'GH_REPO:',
      'RUN_URL:',
    ]),
  ).toBe(true)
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

it('gives every job of every workflow a time limit (TEST-22)', () => {
  for (const file of readdirSync('.github/workflows')) {
    const jobs = jobsOf(file)
    expect(jobs.size, file).toBeGreaterThan(0)
    for (const [name, text] of jobs) expect(text, `${file}: ${name}`).toMatch(/^ {4}timeout-minutes: \d+$/m)
  }
})
it('tests on the lowest supported Node, on 24, on 26 and on the current one, and keeps the input of a run that hangs', () => {
  const test = jobsOf('ci.yml').get('test') ?? ''
  expect(test).toContain("node: ['22.12.0', '24', '26', 'latest']")
  expect(
    inOrder(test, [
      '- run: pnpm test\n        timeout-minutes: 15\n',
      '- if: failure()\n        uses: actions/upload-artifact@v7\n',
      'path: .tmp/fuzz\n',
      'include-hidden-files: true\n',
    ]),
  ).toBe(true)
})
it('reads the corpus through the built package, on Node 24 and on the lowest supported Node (roadmap v2 §7.2)', () => {
  const corpus = jobsOf('ci.yml').get('corpus') ?? ''
  expect(
    inOrder(corpus, [
      '- run: pnpm build\n',
      'path: test/corpus/files/poi\n',
      'key: corpus-poi-',
      "hashFiles('test/corpus/poi.manifest.json')",
      '- run: pnpm corpus:fetch\n',
      '- run: pnpm corpus:run\n',
      '- run: pnpm corpus:gate\n',
      "node-version: '22.12.0'\n",
      '- run: node scripts/corpus-run.mjs --out test/corpus/report.node22.json\n',
      '- run: node scripts/corpus-gate.mjs --report test/corpus/report.node22.json\n',
    ]),
  ).toBe(true)
})
it('checks the built package on the real files: Node 24, the lowest Node, Bun and Deno (TEST-14)', () => {
  const pkg = jobsOf('ci.yml').get('package') ?? ''
  expect(
    inOrder(pkg, [
      '- run: pnpm build\n',
      '- run: pnpm test:dist\n',
      "node-version: '22.12.0'\n",
      '- run: node scripts/dist-e2e.mjs\n',
      '- run: bun scripts/dist-e2e.mjs --esm-only\n',
      '- run: deno run --allow-read --allow-env scripts/dist-e2e.mjs --esm-only\n',
    ]),
  ).toBe(true)
})
it('runs the built ES module in headless Chrome, and builds before the oracle', () => {
  const jobs = jobsOf('ci.yml')
  expect(
    inOrder(jobs.get('browser') ?? '', [
      '- run: pnpm build\n',
      '- run: google-chrome --version\n',
      '- run: pnpm smoke:browser\n',
    ]),
  ).toBe(true)
  expect(inOrder(jobs.get('libreoffice') ?? '', ['- run: pnpm build\n', '- run: pnpm test:oracle\n'])).toBe(true)
})

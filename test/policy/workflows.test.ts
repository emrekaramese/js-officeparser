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
it('runs the long fuzz every night with at least 20,000 runs, and reports a failed night (roadmap §9.5, G2; TEST-22)', () => {
  expect(nightly).toMatch(/^ {2}schedule:\n {4}- cron: '[^']+'$/m)
  expect(nightly).toMatch(/^permissions:\n {2}contents: read$/m)
  expect(nightly).toContain('persist-credentials: false')
  const fuzz = jobsOf('nightly.yml').get('fuzz') ?? ''
  const runs = Number(fuzz.match(/JS_OFFICEPARSER_FUZZ_RUNS: '(\d+)'/)?.[1])
  expect(runs).toBeGreaterThanOrEqual(20_000)
  // A failed night keeps what the fuzz run left behind (the junit report and the input of a run that hung, in the
  // hidden .tmp folder) and reports itself; the issue scripts/nightly-report.mjs opens says the artifact holds them.
  expect(fuzz).toMatch(/^ {6}issues: write$/m)
  expect(
    inOrder(fuzz, [
      'pnpm test:fuzz',
      '.tmp/fuzz/junit.xml',
      'JS_OFFICEPARSER_FUZZ_RUNS',
      '- if: failure()',
      'uses: actions/upload-artifact@',
      'path: .tmp/fuzz',
      'include-hidden-files: true',
      '- if: failure()\n        run: node scripts/nightly-report.mjs',
      'RUN_URL:',
    ]),
  ).toBe(true)
  // The fuzz step stops before the job does, so that a night that hangs still runs the failure steps.
  const step = Number(fuzz.match(/pnpm test:fuzz[\s\S]*?^ {8}timeout-minutes: (\d+)$/m)?.[1])
  const job = Number(fuzz.match(/^ {4}timeout-minutes: (\d+)$/m)?.[1])
  expect(step).toBeLessThan(job)
})

it('runs the oracle against a real LibreOffice in CI (roadmap §9.6)', () => {
  const ci = readFileSync('.github/workflows/ci.yml', 'utf8')
  const job = ci.split(/^ {2}(?=\S)/m).find((s) => /pnpm test:oracle/.test(s))
  expect(job).toMatch(/apt-get install[^\n]*libreoffice/)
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
it('runs the test suite on macOS and Windows in a workflow of its own (roadmap v2 §7.5)', () => {
  const os = readFileSync('.github/workflows/os.yml', 'utf8')
  const ci = readFileSync('.github/workflows/ci.yml', 'utf8')
  expect(os).toMatch(/^ {8}os: \[macos-latest, windows-latest\]$/m)
  expect(os).toMatch(/^ {4}runs-on: \$\{\{ matrix\.os \}\}$/m)
  expect(os).toMatch(/^permissions:\n {2}contents: read$/m)
  expect(os).toContain('persist-credentials: false')
  expect(os).toMatch(/- run: pnpm install --frozen-lockfile\n {6}- run: pnpm test\n/)
  // The same actions, at the same versions, as the CI workflow.
  const actions = (text: string): string[] => [...text.matchAll(/^\s+- uses: (\S+)/gm)].map((m) => m[1] as string)
  expect(actions(os)).toHaveLength(3)
  for (const action of actions(os)) expect(actions(ci), action).toContain(action)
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
it('runs the built ES module in headless Chrome and in workerd, and builds before the oracle', () => {
  const jobs = jobsOf('ci.yml')
  expect(
    inOrder(jobs.get('browser') ?? '', [
      '- run: pnpm build\n',
      '- run: google-chrome --version\n',
      '- run: pnpm smoke:browser\n',
    ]),
  ).toBe(true)
  expect(inOrder(jobs.get('libreoffice') ?? '', ['- run: pnpm build\n', '- run: pnpm test:oracle\n'])).toBe(true)
  expect(inOrder(jobs.get('workerd') ?? '', ['- run: pnpm build\n', '- run: pnpm smoke:workerd\n'])).toBe(true)
})
it('publishes from a pushed tag through npm trusted publishing, and only the tarball the checks tested (DX-14, TEST-15)', () => {
  const release = readFileSync('.github/workflows/release.yml', 'utf8')
  const jobs = jobsOf('release.yml')
  const verify = jobs.get('verify') ?? ''
  const publish = jobs.get('publish') ?? ''
  expect(release).toMatch(
    /^on:\n {2}push:\n {4}tags:\n {6}- 'v\[0-9\]\+\.\[0-9\]\+\.\[0-9\]\+\*'\n {2}workflow_dispatch:$/m,
  )
  // every action is pinned to a commit, with its tag in a comment
  const uses = [...release.matchAll(/uses: (.+)$/gm)].map((m) => m[1] as string)
  expect(uses.length).toBeGreaterThanOrEqual(10)
  for (const u of uses) expect(u).toMatch(/^[\w.-]+\/[\w.-]+@[0-9a-f]{40} # v\d+$/)
  // only the publish job may ask for an identity token, and it waits for the npm environment
  expect(release).toMatch(/^permissions:\n {2}contents: read$/m)
  expect(verify.includes('id-token')).toBe(false)
  expect(publish).toMatch(/^ {4}needs: verify$/m)
  expect(publish).toMatch(/^ {4}environment: npm\n {4}permissions:\n {6}contents: read\n {6}id-token: write$/m)
  // it installs nothing and checks nothing out: it publishes the artifact, and only for a pushed tag
  for (const word of ['actions/checkout', 'pnpm', 'install']) expect(publish.includes(word), word).toBe(false)
  expect(
    inOrder(publish, [
      'actions/download-artifact@',
      'name: package\n',
      "if: github.event_name == 'push'\n",
      'run: npm publish js-officeparser.tgz --tag ',
      "if: github.event_name != 'push'\n",
      'nothing was published',
    ]),
  ).toBe(true)
  const strict = "outputs.dist-tag == 'latest' && '--release' || ''"
  expect(
    inOrder(verify, [
      '- run: pnpm install --frozen-lockfile\n',
      'echo "dist-tag=next"',
      'node scripts/dist-tag.mjs "$version"',
      '- run: pnpm verify\n        env:\n          SMOKE_REQUIRE: bun,deno\n',
      '- run: pnpm smoke:browser\n',
      '- run: pnpm test:oracle\n',
      '- run: pnpm corpus:fetch\n',
      '- run: pnpm corpus:run\n',
      '- run: node scripts/corpus-gate.mjs ',
      strict,
      "node-version: '22.12.0'\n",
      '- run: pnpm test\n',
      '- run: node scripts/dist-e2e.mjs\n',
      '- run: node scripts/smoke.mjs --run\n',
      '- run: node scripts/corpus-run.mjs --out test/corpus/report.node22.json\n',
      '- run: node scripts/corpus-gate.mjs --report test/corpus/report.node22.json ',
      strict,
      'path: .tmp/smoke/js-officeparser.tgz\n',
    ]),
  ).toBe(true)
})
it('verify runs the built package on the real files, and nothing publishes from a developer machine', () => {
  const pkg = JSON.parse(readFileSync('package.json', 'utf8'))
  expect(pkg.scripts.verify).toBe(
    'node scripts/require-node24.mjs && pnpm lint && pnpm typecheck && pnpm test && pnpm build && pnpm check:pkg && pnpm size && pnpm test:dist && pnpm smoke',
  )
  expect(Object.hasOwn(pkg.scripts, 'release')).toBe(false)
  expect(Object.hasOwn(pkg.devDependencies, 'bumpp')).toBe(false)
})

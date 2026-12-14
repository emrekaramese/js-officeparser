// Gated (JS_OFFICEPARSER_ORACLE=1, `pnpm test:oracle`): the hardened profile against a real LibreOffice (spec §6.1
// hardening, spec §9 "external relationships are never followed", spec §11). Each link case runs an unhardened control
// first: if that does not fire, "nothing happened" under the hardened profile proves nothing. The macro case pins
// LibreOffice's own behaviour instead (see there).
// The macro writes only into a scratch folder; the link servers listen on 127.0.0.1 only and close in `finally`.
import { existsSync, mkdirSync, readFileSync, realpathSync, writeFileSync } from 'node:fs'
import { createServer } from 'node:http'
import type { AddressInfo } from 'node:net'
import { dirname, join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { strFromU8, unzipSync } from 'fflate'
import { runSoffice, type SofficeRun } from '../../src/libreoffice/process.ts'
import { registryModifications, sofficeArgs, sofficeEnv } from '../../src/libreoffice/profile.ts'
import { convertWithLibreOffice } from '../../src/libreoffice.ts'
import { enc } from '../helpers/common.ts'
import { scratchDir } from '../helpers/libreoffice.ts'
import { oracleSoffice } from '../helpers/oracle.ts'

const soffice = await oracleSoffice()
const SRC = new URL('../fixtures/src/', import.meta.url)
const SRC_MACRO = new URL('macro-autorun.fodt', SRC)
const SRC_LINKED = new URL('linked-section.fodt', SRC)
const SRC_IMAGE = new URL('linked-image.fodt', SRC)

interface Probe {
  fodt: string
  /** The scratch path `__MARKER__` became. */
  marker: string
  /** True once the marker file exists or the server got at least one request. */
  fired(): boolean
  /** Closes the server, if there is one. */
  close(): void
}

/**
 * A template made live: `__MARKER__` becomes a scratch path for the macro to write, `__PORT__` the port of a fresh
 * 127.0.0.1 server that counts the requests it gets (and answers each with 404).
 */
async function probe(src: URL): Promise<Probe> {
  let fodt = readFileSync(src, 'utf8')
  const marker = join(scratchDir(), 'fired')
  fodt = fodt.replaceAll('__MARKER__', marker)
  if (!fodt.includes('__PORT__')) return { fodt, marker, fired: () => existsSync(marker), close: () => {} }
  let requests = 0
  const server = createServer((_req, res) => {
    requests++
    res.writeHead(404).end()
  })
  await new Promise<void>((resolve, reject) => {
    server.once('error', reject)
    server.listen(0, '127.0.0.1', resolve)
  })
  const { port } = server.address() as AddressInfo
  return {
    fodt: fodt.replaceAll('__PORT__', String(port)),
    marker,
    fired: () => existsSync(marker) || requests > 0,
    close: () => {
      server.close()
      server.closeAllConnections()
    },
  }
}

/** `xcu` with the value of one item replaced; throws unless exactly one item has that path and name. */
function withValue(xcu: string, path: string, name: string, value: string): string {
  const lines = xcu.split('\n')
  const at = lines.flatMap((l, i) => (l.includes(`oor:path="${path}"`) && l.includes(`oor:name="${name}"`) ? [i] : []))
  if (at.length !== 1) throw new Error(`${path}/${name} is in the profile ${at.length} times`)
  const i = at[0] as number
  lines[i] = (lines[i] as string).replace(/<value>[^<]*<\/value>/, `<value>${value}</value>`)
  return lines.join('\n')
}

const SCRIPTING = '/org.openoffice.Office.Common/Security/Scripting'
// The unhardened control: macros allowed without asking, links from any document, Writer links always updated, active
// content allowed. DisableActiveContent alone blocks both links, so a control that kept it would still be hardened.
const OPEN = [
  [SCRIPTING, 'MacroSecurityLevel', '0'],
  [SCRIPTING, 'DisableMacrosExecution', 'false'],
  [SCRIPTING, 'BlockUntrustedRefererLinks', 'false'],
  [SCRIPTING, 'DisableActiveContent', 'false'],
  ['/org.openoffice.Office.Writer/Content/Update', 'Link', '2'],
].reduce(
  (xcu, [path, name, value]) => withValue(xcu, path as string, name as string, value as string),
  registryModifications(),
)

/**
 * Converts `fodt` to DOCX without the converter: a scratch folder with a profile holding `xcu`, then runSoffice with
 * sofficeArgs and sofficeEnv, as the converter does.
 */
async function convertWithProfile(
  path: string,
  fodt: string,
  xcu: string,
): Promise<{ run: SofficeRun; profile: string; output: string }> {
  const dir = scratchDir()
  const profile = join(dir, 'profile')
  mkdirSync(join(profile, 'user'), { recursive: true })
  writeFileSync(join(profile, 'user', 'registrymodifications.xcu'), xcu)
  mkdirSync(join(dir, 'in'))
  mkdirSync(join(dir, 'out'))
  const input = join(dir, 'in', 'input.fodt')
  writeFileSync(input, fodt)
  const run = await runSoffice({
    path,
    args: sofficeArgs({
      profileUrl: pathToFileURL(profile).href,
      inFilter: undefined,
      convertTo: 'docx:MS Word 2007 XML',
      outDir: join(dir, 'out'),
      input,
    }),
    env: sofficeEnv(process.env, dir, process.platform),
    cwd: dir,
    timeoutMs: 120_000,
    signal: undefined,
  })
  return { run, profile, output: join(dir, 'out', 'input.docx') }
}

const decode = (s: string): string =>
  s.replace(
    /&(apos|quot|lt|gt|amp);/g,
    (_, e: string) => ({ apos: "'", quot: '"', lt: '<', gt: '>', amp: '&' })[e] ?? '',
  )

/** The items of a registrymodifications.xcu, keyed by path and name (entities decoded), with their values. */
function profileItems(xcu: string): Map<string, string | undefined> {
  const items = new Map<string, string | undefined>()
  for (const m of xcu.matchAll(/<item oor:path="([^"]*)"><prop oor:name="([^"]*)"[^>]*>(?:<value>([^<]*)<\/value>)?/g))
    items.set(`${decode(m[1] as string)} ${decode(m[2] as string)}`, m[3] === undefined ? undefined : decode(m[3]))
  return items
}

/** The registry folder of the installation `path` belongs to: ../share/registry (Linux) or ../Resources/registry
 *  (macOS) from the folder of the real program file. Throws when neither holds a main.xcd. */
function registryDir(path: string): string {
  const program = dirname(realpathSync(path))
  const dirs = [join(program, '..', 'share', 'registry'), join(program, '..', 'Resources', 'registry')]
  const dir = dirs.find((d) => existsSync(join(d, 'main.xcd')))
  if (dir === undefined) throw new Error(`No LibreOffice registry folder (main.xcd) in ${dirs.join(' or ')}`)
  return dir
}

const UPDATE_CHECK =
  "/org.openoffice.Office.Jobs/Jobs/org.openoffice.Office.Jobs:Job['UpdateCheck']/Arguments AutoCheckEnabled"

/** The text of a DOCX's main document part. */
const documentXml = (docx: Uint8Array): string => strFromU8(unzipSync(docx)['word/document.xml'] ?? new Uint8Array())

// POSIX only, like every test that starts a process.
describe.runIf(soffice !== undefined && process.platform !== 'win32')('oracle: the hardened profile', () => {
  // A pin of LibreOffice's behaviour, not a control-then-hardened check (developer decision). LibreOffice 26.8.2.2's
  // --convert-to runs no document macro at any setting: not on dom:load, office:load-finished, dom:unload,
  // office:save-to or office:new, not at security level 0 or 2, not from a trusted location, not with active content
  // allowed, and a Calc formula calling a document Basic function gives #NAME?. The same Basic code does run as an
  // application macro (macro:///). So even the unhardened OPEN profile writes no marker. If a later LibreOffice starts
  // running document macros during a conversion, the first assertion fails: recheck then that the hardened profile
  // still blocks them, and turn this back into a control. The profile guard below pins MacroSecurityLevel 3 and
  // DisableMacrosExecution true after a real run.
  it('runs no document macro, unhardened or hardened (pins LibreOffice 26.8 behaviour)', {
    timeout: 360_000,
  }, async () => {
    const open = await probe(SRC_MACRO)
    // The probe is armed: the macro writes the marker, and the load binding resolves (decision 71: without xmlns:dom,
    // LibreOffice dropped the binding on import, and "no marker" would prove nothing about macros).
    expect(open.fodt).toContain(`Open "${open.marker}" For Output`)
    expect(open.fodt).toContain('xmlns:dom="http://www.w3.org/2001/xml-events"')
    expect(open.fodt).toContain(
      'script:event-name="dom:load" xlink:type="simple" xlink:href="vnd.sun.star.script:Standard.Module1.Main?language=Basic&amp;location=document"',
    )
    const { run, output } = await convertWithProfile(soffice as string, open.fodt, OPEN)
    expect(run).toMatchObject({ code: 0, signal: null, timedOut: false })
    expect(documentXml(readFileSync(output))).toContain('Macro probe.')
    expect(open.fired(), 'LibreOffice ran a document macro during a conversion: recheck the hardened profile').toBe(
      false,
    )
    const hardened = await probe(SRC_MACRO)
    expect(hardened.fodt).toContain(`Open "${hardened.marker}" For Output`)
    const docx = await convertWithLibreOffice(enc(hardened.fodt), {
      path: soffice as string,
      to: 'docx',
      extension: 'fodt',
    })
    expect(documentXml(docx)).toContain('Macro probe.')
    expect(hardened.fired()).toBe(false)
  })

  for (const [name, src] of [
    ['never loads a linked section from the network', SRC_LINKED],
    ['never fetches an externally linked image', SRC_IMAGE],
  ] as const)
    it(name, { timeout: 360_000 }, async () => {
      const control = await probe(src)
      try {
        await convertWithProfile(soffice as string, control.fodt, OPEN)
      } finally {
        control.close()
      }
      expect(control.fired(), 'the unhardened control must fire, or this test proves nothing').toBe(true)
      const hardened = await probe(src)
      try {
        await convertWithLibreOffice(enc(hardened.fodt), { path: soffice as string, to: 'docx', extension: 'fodt' })
      } finally {
        hardened.close()
      }
      expect(hardened.fired()).toBe(false)
    })

  // Controller ruling (Task 13, decision 58): an untyped prop once made LibreOffice stop reading the profile and drop
  // every later item, the en-US locale among them, without any error.
  it('keeps every hardened profile item after a real run, and converts in en-US', { timeout: 360_000 }, async () => {
    const source = readFileSync(new URL('legacy-word.fodt', SRC), 'utf8')
    const { run, profile, output } = await convertWithProfile(soffice as string, source, registryModifications())
    expect(run).toMatchObject({ code: 0, signal: null, timedOut: false })
    expect(existsSync(output)).toBe(true)
    const written = profileItems(registryModifications())
    expect(written.size).toBe(registryModifications().match(/<item /g)?.length)
    expect(written.has(UPDATE_CHECK)).toBe(true)
    const after = profileItems(readFileSync(join(profile, 'user', 'registrymodifications.xcu'), 'utf8'))
    expect(after.size, 'LibreOffice rewrote the profile with its own items').toBeGreaterThan(written.size)
    // The UpdateCheck job is defined only by onlineupdate.xcd, which distribution builds often leave out. LibreOffice
    // then ignores the item for the missing set member ("item of bad path"), reads on, and leaves it out of its rewrite.
    // Only that one item is excused, and only then: every other item must survive with its value.
    if (!existsSync(join(registryDir(soffice as string), 'onlineupdate.xcd'))) {
      expect(after.has(UPDATE_CHECK), 'without onlineupdate.xcd LibreOffice ignores the UpdateCheck item').toBe(false)
      written.delete(UPDATE_CHECK)
    }
    expect(Object.fromEntries([...written.keys()].map((k) => [k, after.get(k)]))).toEqual(Object.fromEntries(written))

    // The locale must come from the profile: the source sets no language of its own.
    expect(source).not.toMatch(/fo:language|fo:country|dc:language/)
    const parts = unzipSync(
      await convertWithLibreOffice(enc(source), { path: soffice as string, to: 'docx', extension: 'fodt' }),
    )
    for (const [part, data] of Object.entries(parts))
      if (/\.(xml|rels)$/.test(part)) expect(strFromU8(data), part).not.toMatch(/en-TR|fo:country="TR"/)
    expect(strFromU8(parts['docProps/core.xml'] ?? new Uint8Array())).toContain('<dc:language>en-US</dc:language>')
    expect(strFromU8(parts['word/styles.xml'] ?? new Uint8Array())).toContain('w:lang w:val="en-US"')
  })
})

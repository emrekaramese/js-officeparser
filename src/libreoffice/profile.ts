// Pure builders for the LibreOffice child process: filter tables, the hardened profile,
// the command line and the environment. Imports types only: scripts/gen-fixtures.mjs loads
// this file directly through Node's type stripping (no enums, namespaces or parameter properties).
import type { ConvertibleFormat, OfficeFormat } from '../api/types'

/** Import filters to try per source format, in order; the next one is tried when no output appears. */
export const INPUT_FILTERS: Readonly<Record<ConvertibleFormat, readonly string[]>> = {
  doc: ['MS Word 97', 'MS Word 95', 'MS WinWord 6.0'],
  xls: ['MS Excel 97', 'MS Excel 95', 'MS Excel 5.0/95'],
  ppt: ['MS PowerPoint 97'],
  rtf: ['Rich Text Format'],
  odt: ['writer8'],
  ods: ['calc8'],
  odp: ['impress8'],
  xlsb: ['Calc MS Excel 2007 Binary'],
}

export const OUTPUT_FILTERS: Readonly<Record<OfficeFormat, string>> = {
  docx: 'MS Word 2007 XML',
  xlsx: 'Calc MS Excel 2007 XML',
  pptx: 'Impress MS PowerPoint 2007 XML',
}

const SCRIPTING = '/org.openoffice.Office.Common/Security/Scripting'

// [path, name, value, type]; Link 0 (Writer) and 1 (Calc, LM_NEVER) both mean "never update links". A prop of an
// extensible group (the UpdateCheck job's Arguments) needs its type: without it LibreOffice stops reading the file there
// and silently drops every later item, the en-US locale included. That item comes last, so no other item can depend on
// it: it is the only one in an extensible group, and its job is defined only by onlineupdate.xcd, which distribution
// builds often leave out (LibreOffice then ignores the item).
const PROFILE_ITEMS: ReadonlyArray<readonly [string, string, string, string?]> = [
  [SCRIPTING, 'MacroSecurityLevel', '3'],
  [SCRIPTING, 'DisableMacrosExecution', 'true'],
  [SCRIPTING, 'BlockUntrustedRefererLinks', 'true'],
  [SCRIPTING, 'DisableActiveContent', 'true'],
  [SCRIPTING, 'DisablePythonRuntime', 'true'],
  ['/org.openoffice.Office.Writer/Content/Update', 'Link', '0'],
  ['/org.openoffice.Office.Calc/Content/Update', 'Link', '1'],
  ['/org.openoffice.Office.Recovery/AutoSave', 'Enabled', 'false'],
  ['/org.openoffice.Office.Recovery/RecoveryInfo', 'Enabled', 'false'],
  ['/org.openoffice.Setup/L10N', 'ooLocale', 'en-US'],
  ['/org.openoffice.Setup/L10N', 'ooSetupSystemLocale', 'en-US'],
  ['/org.openoffice.Office.Linguistic/General', 'DefaultLocale', 'en-US'],
  [
    "/org.openoffice.Office.Jobs/Jobs/org.openoffice.Office.Jobs:Job['UpdateCheck']/Arguments",
    'AutoCheckEnabled',
    'false',
    'xs:boolean',
  ],
]

const escapeAttr = (s: string): string => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;')

/** Content of the profile's user/registrymodifications.xcu. */
export function registryModifications(): string {
  const lines = PROFILE_ITEMS.map(([path, name, value, type]) => {
    const typed = type === undefined ? '' : ` oor:type="${type}"`
    return `<item oor:path="${escapeAttr(path)}"><prop oor:name="${name}" oor:op="fuse"${typed}><value>${value}</value></prop></item>`
  })
  return [
    '<?xml version="1.0" encoding="UTF-8"?>',
    '<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">',
    ...lines,
    '</oor:items>',
    '',
  ].join('\n')
}

export interface SofficeArgsInput {
  profileUrl: string
  inFilter: string | undefined
  convertTo: string
  outDir: string
  input: string
}

/** One array element per argument; never joined into a shell string. */
export function sofficeArgs(job: SofficeArgsInput): string[] {
  return [
    '--headless',
    '--norestore',
    '--nologo',
    '--nodefault',
    '--nolockcheck',
    `-env:UserInstallation=${job.profileUrl}`,
    ...(job.inFilter === undefined ? [] : [`--infilter=${job.inFilter}`]),
    '--convert-to',
    job.convertTo,
    '--outdir',
    job.outDir,
    job.input,
  ]
}

/** Minimal child environment: nothing from the parent except what the platform needs to start. */
export function sofficeEnv(
  parent: Readonly<Record<string, string | undefined>>,
  dir: string,
  platform: string,
): Record<string, string> {
  const env: Record<string, string> = {}
  if (platform === 'win32') {
    const path = parent.PATH ?? parent.Path
    if (path !== undefined) env.PATH = path
    if (parent.SystemRoot !== undefined) env.SystemRoot = parent.SystemRoot
    if (parent.windir !== undefined) env.windir = parent.windir
    env.USERPROFILE = dir
    env.APPDATA = dir
    env.LOCALAPPDATA = dir
    env.TMP = dir
    env.TEMP = dir
    return env
  }
  if (parent.PATH !== undefined) env.PATH = parent.PATH
  env.HOME = dir
  env.TMPDIR = dir
  env.TMP = dir
  env.TEMP = dir
  env.LANG = 'en_US.UTF-8'
  return env
}

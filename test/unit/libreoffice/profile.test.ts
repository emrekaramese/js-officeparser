import {
  INPUT_FILTERS,
  OUTPUT_FILTERS,
  registryModifications,
  sofficeArgs,
  sofficeEnv,
} from '../../../src/libreoffice/profile.ts'

const SCRIPTING = '/org.openoffice.Office.Common/Security/Scripting'
// [path, name, value, type]. AutoCheckEnabled sits in an extensible group, where LibreOffice needs the value's type:
// without it LibreOffice stops reading the file there and silently drops every later item (the en-US locale with them).
// It comes last: its path also depends on onlineupdate.xcd, which distribution builds often leave out.
const ITEMS: Array<[string, string, string, string?]> = [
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

describe('libreoffice profile', () => {
  it('writes a hardened, en-US registrymodifications.xcu', () => {
    const xcu = registryModifications()
    expect(
      xcu.startsWith(
        '<?xml version="1.0" encoding="UTF-8"?>\n<oor:items xmlns:oor="http://openoffice.org/2001/registry" ' +
          'xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">',
      ),
    ).toBe(true)
    expect(xcu.trimEnd().endsWith('</oor:items>')).toBe(true)
    expect(xcu.endsWith('\n')).toBe(true)
    for (const [path, name, value, type] of ITEMS) {
      const typed = type === undefined ? '' : ` oor:type="${type}"`
      expect(xcu).toContain(
        `<item oor:path="${path}"><prop oor:name="${name}" oor:op="fuse"${typed}><value>${value}</value></prop></item>`,
      )
    }
    expect(xcu.match(/<item /g)).toHaveLength(ITEMS.length)
    // Decision 58: no item can follow the one in an extensible group whose path rests on an optional .xcd.
    expect(
      xcu
        .split('\n')
        .filter((l) => l.startsWith('<item '))
        .at(-1),
    ).toContain("Job['UpdateCheck']/Arguments")
  })

  it('builds the command line as one element per argument', () => {
    const job = {
      profileUrl: 'file:///t/p',
      convertTo: 'docx:MS Word 2007 XML',
      outDir: '/t/out',
      input: '/t/in/input.doc',
    }
    const head = [
      '--headless',
      '--norestore',
      '--nologo',
      '--nodefault',
      '--nolockcheck',
      '-env:UserInstallation=file:///t/p',
    ]
    const tail = ['--convert-to', 'docx:MS Word 2007 XML', '--outdir', '/t/out', '/t/in/input.doc']
    expect(sofficeArgs({ ...job, inFilter: 'MS Word 97' })).toEqual([...head, '--infilter=MS Word 97', ...tail])
    expect(sofficeArgs({ ...job, inFilter: undefined })).toEqual([...head, ...tail])
  })

  it('names the input filters to try for each convertible format, and the OOXML output filters', () => {
    expect(INPUT_FILTERS).toEqual({
      doc: ['MS Word 97', 'MS Word 95', 'MS WinWord 6.0'],
      xls: ['MS Excel 97', 'MS Excel 95', 'MS Excel 5.0/95'],
      ppt: ['MS PowerPoint 97'],
      rtf: ['Rich Text Format'],
      odt: ['writer8'],
      ods: ['calc8'],
      odp: ['impress8'],
      xlsb: ['Calc MS Excel 2007 Binary'],
    })
    expect(OUTPUT_FILTERS).toEqual({
      docx: 'MS Word 2007 XML',
      xlsx: 'Calc MS Excel 2007 XML',
      pptx: 'Impress MS PowerPoint 2007 XML',
    })
  })

  it('passes a minimal environment: no secret of the application reaches LibreOffice', () => {
    const parent = { PATH: '/usr/bin', HOME: '/Users/x', AWS_SECRET_ACCESS_KEY: 's', Path: 'ignored' }
    expect(sofficeEnv(parent, '/t/d', 'darwin')).toEqual({
      PATH: '/usr/bin',
      HOME: '/t/d',
      TMPDIR: '/t/d',
      TMP: '/t/d',
      TEMP: '/t/d',
      LANG: 'en_US.UTF-8',
    })
    expect(sofficeEnv({}, '/t/d', 'linux')).toEqual({
      HOME: '/t/d',
      TMPDIR: '/t/d',
      TMP: '/t/d',
      TEMP: '/t/d',
      LANG: 'en_US.UTF-8',
    })
    expect(
      sofficeEnv(
        { Path: 'C:\\W', SystemRoot: 'C:\\Windows', windir: 'C:\\Windows', APPDATA: 'C:\\U' },
        'D:\\t',
        'win32',
      ),
    ).toEqual({
      PATH: 'C:\\W',
      SystemRoot: 'C:\\Windows',
      windir: 'C:\\Windows',
      USERPROFILE: 'D:\\t',
      APPDATA: 'D:\\t',
      LOCALAPPDATA: 'D:\\t',
      TMP: 'D:\\t',
      TEMP: 'D:\\t',
    })
  })
})

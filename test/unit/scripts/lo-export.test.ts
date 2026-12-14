// LibreOffice's direct export with the stand-in soffice (test/helpers/fake-soffice.mjs): no LibreOffice is started.
import { readdirSync, rmSync } from 'node:fs'
import { join } from 'node:path'
import {
  CALC_EXTENSIONS,
  CSV_FILTER,
  familyOf,
  loDirectText,
  TXT_FILTER,
  trackedDeletions,
  WRITER_EXTENSIONS,
} from '../../../scripts/lo-export.mjs'
import { enc } from '../../helpers/common.ts'
import { buildDocx, w } from '../../helpers/docx.ts'
import { alive, b64, FAKE_SOFFICE, fakeLine, readPids, scratchDir, waitUntil } from '../../helpers/libreoffice.ts'

it('knows which LibreOffice application exports an extension', () => {
  expect(['docx', 'dotm', 'doc', 'rtf', 'odt'].map(familyOf)).toEqual([
    'writer',
    'writer',
    'writer',
    'writer',
    'writer',
  ])
  expect(['xlsx', 'xlsb', 'xls', 'ods'].map(familyOf)).toEqual(['calc', 'calc', 'calc', 'calc'])
  expect(['pptx', 'ppt', 'odp', 'pdf', ''].map(familyOf)).toEqual([
    undefined,
    undefined,
    undefined,
    undefined,
    undefined,
  ])
  expect([WRITER_EXTENSIONS.size, CALC_EXTENSIONS.size]).toEqual([9, 9])
})
it('asks Writer for UTF-8 text and Calc for every sheet as tab-separated UTF-8 text, as shown', () => {
  expect(TXT_FILTER).toBe('txt:Text (encoded):UTF8')
  expect(CSV_FILTER).toBe('csv:Text - txt - csv (StarCalc):9,34,76,1,,0,false,true,false,false,false,-1')
})
it('has no direct export for a presentation, and starts no process to find that out', async () => {
  expect(await loDirectText(enc('x'), 'pptx', { soffice: '/nonexistent/soffice' })).toEqual({
    status: 'unsupported',
    text: '',
  })
})
it('reads the text of tracked deletions from a DOCX, and nothing from other bytes', () => {
  const deleted = (id: number, inner: string) => `<w:del w:id="${id}" w:author="a"><w:r>${inner}</w:r></w:del>`
  const body = w.p(
    w.r('kalan ') +
      deleted(1, '<w:delText xml:space="preserve">silinen &amp; metin</w:delText>') +
      deleted(2, '<w:delText>ikinci</w:delText>'),
  )
  expect(trackedDeletions(buildDocx({ body }))).toBe('silinen & metin ikinci')
  expect(trackedDeletions(buildDocx({ body: w.para('silme yok') }))).toBe('')
  expect(trackedDeletions(enc('not a zip'))).toBe('')
})

describe.skipIf(process.platform === 'win32')('loDirectText with the stand-in soffice', () => {
  const run = (command: string, extension: string, t: string, timeoutMs?: number) =>
    loDirectText(fakeLine(command), extension, {
      soffice: FAKE_SOFFICE,
      tempDir: t,
      ...(timeoutMs === undefined ? {} : { timeoutMs }),
    })

  it('gives the exported text, and failed for no output, an unclean exit or a soffice that cannot start', {
    timeout: 60_000,
  }, async () => {
    const t = scratchDir()
    expect(await run(`ok ${b64(enc('Merhaba dünya\n'))}`, 'docx', t)).toEqual({ status: 'ok', text: 'Merhaba dünya\n' })
    expect(await run(`ok ${b64(enc('a\tb\n'))}`, 'xlsx', t)).toEqual({ status: 'ok', text: 'a\tb\n' })
    expect(await run('none', 'docx', t)).toEqual({ status: 'failed', text: '' })
    expect(await run(`exit 3 ${b64(enc('partial output'))}`, 'docx', t)).toEqual({ status: 'failed', text: '' })
    expect(await loDirectText(fakeLine('none'), 'docx', { soffice: join(t, 'missing-soffice'), tempDir: t })).toEqual({
      status: 'failed',
      text: '',
    })
    expect(readdirSync(t)).toEqual([])
  })
  it('stops an export that writes past the file size limit', { timeout: 60_000 }, async () => {
    const t = scratchDir()
    // 200 MiB asked for, 100 MiB allowed: without the limit this would be read back as text
    expect(await run(`big ${200 * 1024 * 1024}`, 'docx', t)).toEqual({ status: 'failed', text: '' })
    expect(readdirSync(t)).toEqual([])
  })
  it('kills the whole process group at the time limit', { timeout: 60_000 }, async () => {
    const t = scratchDir()
    expect(await run('stall 30000', 'docx', t, 400)).toEqual({ status: 'timeout', text: '' })
    const pidfile = join(t, 'pids')
    expect(await run(`hang ${pidfile}`, 'docx', t, 1500)).toEqual({ status: 'timeout', text: '' })
    const pids = readPids(pidfile)
    await waitUntil(() => !pids.some(alive))
    rmSync(pidfile)
    expect(readdirSync(t)).toEqual([])
  })
})

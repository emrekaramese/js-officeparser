// What the hook hands to convertFile, and which failures become null. convertFile is a stub here: no process starts,
// so the job can be read exactly; the e2e file runs the real one against the fake soffice.
import { tmpdir } from 'node:os'
import { isAbsolute, resolve } from 'node:path'
import type { ConvertibleFormat, OfficeFormat } from '../../../src/api/types.ts'
import { convertFile, LibreOfficeError } from '../../../src/libreoffice/convert.ts'
import { createLibreOffice } from '../../../src/libreoffice/converter.ts'
import { INPUT_FILTERS } from '../../../src/libreoffice/profile.ts'

vi.mock('../../../src/libreoffice/convert.ts', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../../../src/libreoffice/convert.ts')>()
  return { ...actual, convertFile: vi.fn(async () => new Uint8Array([1])) }
})

const TARGET: Record<ConvertibleFormat, OfficeFormat> = {
  doc: 'docx',
  rtf: 'docx',
  odt: 'docx',
  xls: 'xlsx',
  xlsb: 'xlsx',
  ods: 'xlsx',
  ppt: 'pptx',
  odp: 'pptx',
}

const never = () => Promise.resolve<string | undefined>(undefined)

beforeEach(() => {
  vi.mocked(convertFile).mockClear()
})

it.each(Object.keys(TARGET) as ConvertibleFormat[])(
  'hands a %s file to convertFile with its input filters, its own extension and the resolved options',
  async (from) => {
    const convert = createLibreOffice(
      { path: 'bin/soffice', tempDir: 'relative/tmp', timeoutMs: 1234, concurrency: 3 },
      never,
    )
    const bytes = new Uint8Array([7, 8, 9])
    const signal = new AbortController().signal
    expect(await convert({ bytes, from, to: TARGET[from], maxBytes: 4321, signal })).toEqual(new Uint8Array([1]))
    expect(vi.mocked(convertFile).mock.calls).toEqual([
      [
        bytes,
        {
          path: resolve('bin/soffice'),
          to: TARGET[from],
          inFilters: INPUT_FILTERS[from],
          extension: from,
          tempDir: resolve('relative/tmp'),
          timeoutMs: 1234,
          maxBytes: 4321,
          signal,
        },
      ],
    ])
  },
)

it('uses os.tmpdir() of the moment when no tempDir is given, and keeps a bare soffice name for PATH', async () => {
  const convert = createLibreOffice({ path: 'soffice' }, never)
  await convert({ bytes: new Uint8Array(1), from: 'odt', to: 'docx', maxBytes: Number.POSITIVE_INFINITY })
  vi.stubEnv('TMPDIR', resolve('elsewhere'))
  await convert({ bytes: new Uint8Array(1), from: 'odt', to: 'docx', maxBytes: 1 })
  const jobs = vi.mocked(convertFile).mock.calls.map(([, job]) => job)
  expect(jobs.map((j) => [j.path, j.maxBytes, j.signal])).toEqual([
    ['soffice', Number.POSITIVE_INFINITY, undefined],
    ['soffice', 1, undefined],
  ])
  expect(jobs[1]?.tempDir).toBe(tmpdir())
  expect(jobs.every((j) => isAbsolute(j.tempDir))).toBe(true)
})

it('resolves a relative path once, when the converter is made', async () => {
  const at = resolve('bin/soffice')
  const convert = createLibreOffice({ path: 'bin/soffice' }, never)
  const cwd = vi.spyOn(process, 'cwd').mockReturnValue(resolve('/somewhere/else'))
  try {
    await convert({ bytes: new Uint8Array(1), from: 'doc', to: 'docx', maxBytes: 1 })
  } finally {
    cwd.mockRestore()
  }
  expect(vi.mocked(convertFile).mock.calls[0]?.[1].path).toBe(at)
})

it.each([
  ['exit', 'LibreOffice exited with code 1.'],
  ['timeout', 'LibreOffice did not finish within 5 ms; the process tree was killed.'],
  ['no-output', 'LibreOffice produced no output file.'],
] as const)("turns a LibreOfficeError '%s' into null only for a natively readable file", async (kind, message) => {
  const failure = new LibreOfficeError(kind, message, 'tail')
  vi.mocked(convertFile).mockRejectedValue(failure)
  try {
    const convert = createLibreOffice({ path: '/x/soffice' }, never)
    const call = (native: boolean | undefined) =>
      convert({
        bytes: new Uint8Array(1),
        from: 'doc',
        to: 'docx',
        maxBytes: 1,
        ...(native === undefined ? {} : { native }),
      })
    expect(await call(true)).toBeNull()
    await expect(call(false)).rejects.toBe(failure)
    await expect(call(undefined)).rejects.toBe(failure)
  } finally {
    vi.mocked(convertFile).mockReset()
  }
})

it('throws any other failure even for a natively readable file', async () => {
  const failure = new Error('The converted file is not a regular file.')
  vi.mocked(convertFile).mockRejectedValue(failure)
  try {
    const convert = createLibreOffice({ path: '/x/soffice' }, never)
    await expect(
      convert({ bytes: new Uint8Array(1), from: 'doc', to: 'docx', maxBytes: 1, native: true }),
    ).rejects.toBe(failure)
  } finally {
    vi.mocked(convertFile).mockReset()
  }
})

it('rejects with signal.reason when the signal aborted while a failure came back', async () => {
  const c = new AbortController()
  const reason = new Error('stop')
  vi.mocked(convertFile).mockImplementation(async () => {
    c.abort(reason)
    throw new LibreOfficeError('exit', 'LibreOffice exited with code 1.', '')
  })
  try {
    const convert = createLibreOffice({ path: '/x/soffice' }, never)
    await expect(
      convert({ bytes: new Uint8Array(1), from: 'doc', to: 'docx', maxBytes: 1, signal: c.signal, native: true }),
    ).rejects.toBe(reason)
  } finally {
    vi.mocked(convertFile).mockReset()
  }
})

it('rejects a signal without removeEventListener with a TypeError up front', async () => {
  const convert = createLibreOffice({ path: '/x/soffice' }, never)
  const signal = { aborted: false, addEventListener() {} } as unknown as AbortSignal
  await expect(convert({ bytes: new Uint8Array(1), from: 'doc', to: 'docx', maxBytes: 1, signal })).rejects.toThrow(
    TypeError,
  )
  expect(convertFile).not.toHaveBeenCalled()
})

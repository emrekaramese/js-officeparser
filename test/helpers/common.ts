import { resolveOptions } from '../../src/api/options.ts'
import type { ExtractFailure, ExtractOptions, ExtractResult, ExtractSuccess } from '../../src/api/types.ts'
import { type Ctx, createCtx } from '../../src/core/context.ts'

/** UTF-8 bytes of `s`. */
export function enc(s: string): Uint8Array {
  return new TextEncoder().encode(s)
}

/** UTF-16LE bytes of `s`, preceded by the byte order mark FF FE unless `bom` is false. */
export function utf16le(s: string, bom = true): Uint8Array {
  const start = bom ? 2 : 0
  const out = new Uint8Array(start + s.length * 2)
  if (bom) out.set([0xff, 0xfe])
  const view = new DataView(out.buffer)
  for (let i = 0; i < s.length; i++) view.setUint16(start + i * 2, s.charCodeAt(i), true)
  return out
}

/** The parts joined into one new buffer. */
export function concat(...parts: Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0))
  let at = 0
  for (const p of parts) {
    out.set(p, at)
    at += p.length
  }
  return out
}

/** A fresh extraction context for `opts` (defaults when omitted). */
export function ctx(opts?: ExtractOptions): Ctx {
  return createCtx(resolveOptions(opts ?? {}))
}

/** A `[Content_Types].xml` with the usual defaults and a single override giving `part` the type `contentType`. */
export function ctFor(part: string, contentType: string): string {
  const name = part.startsWith('/') ? part : `/${part}`
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    `<Override PartName="${name}" ContentType="${contentType}"/>` +
    '</Types>'
  )
}

/** Narrows `r` to a success; fails the test, showing the result, when it is not one. */
export function asSuccess(r: ExtractResult): ExtractSuccess {
  if (r.status === 'error') return expect.fail(`Expected a successful result, got ${JSON.stringify(r)}`)
  return r
}

/** Narrows `r` to a failure; fails the test, showing the result, when it is not one. */
export function asFailure(r: ExtractResult): ExtractFailure {
  if (r.status !== 'error') return expect.fail(`Expected a failed result, got ${JSON.stringify(r)}`)
  return r
}

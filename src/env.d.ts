// Minimal ambient types for the web platform APIs the core uses.
// The core compiles without the DOM lib and without @types/node, so only the members it needs are declared here.
// Each declaration is a structural subset of the DOM lib and @types/node, so core code that type-checks here
// also type-checks under @types/node (tests, CLI). Extend this file when the core starts using another member.
// This file is never imported, so these globals do not leak into the published declaration files.

interface Blob {
  readonly size: number
  slice(start?: number, end?: number, contentType?: string): Blob
  arrayBuffer(): Promise<ArrayBuffer>
}
declare var Blob: {
  readonly prototype: Blob
  new (): Blob
}

interface ReadableStreamReadValueResult<T> {
  done: false
  value: T
}
interface ReadableStreamReadDoneResult<T> {
  done: true
  value: T | undefined
}
type ReadableStreamReadResult<T> = ReadableStreamReadValueResult<T> | ReadableStreamReadDoneResult<T>

interface ReadableStreamDefaultReader<R = unknown> {
  read(): Promise<ReadableStreamReadResult<R>>
  cancel(reason?: unknown): Promise<void>
  releaseLock(): void
}

interface ReadableStream<R = unknown> {
  getReader(): ReadableStreamDefaultReader<R>
}
declare var ReadableStream: {
  readonly prototype: ReadableStream
  new <R = unknown>(): ReadableStream<R>
}

interface WritableStreamDefaultWriter<W = unknown> {
  write(chunk: W): Promise<void>
  close(): Promise<void>
  abort(reason?: unknown): Promise<void>
}

interface WritableStream<W = unknown> {
  getWriter(): WritableStreamDefaultWriter<W>
}

type CompressionFormat = 'deflate' | 'deflate-raw' | 'gzip'

interface DecompressionStream {
  readonly readable: ReadableStream<Uint8Array>
  readonly writable: WritableStream<Uint8Array>
}
declare var DecompressionStream: {
  readonly prototype: DecompressionStream
  new (format: CompressionFormat): DecompressionStream
}

interface TextDecodeOptions {
  stream?: boolean
}
interface TextDecoderOptions {
  fatal?: boolean
  ignoreBOM?: boolean
}
interface TextDecoder {
  readonly encoding: string
  decode(input?: ArrayBufferView | ArrayBuffer, options?: TextDecodeOptions): string
}
declare var TextDecoder: {
  readonly prototype: TextDecoder
  new (label?: string, options?: TextDecoderOptions): TextDecoder
}

interface AbortSignal {
  readonly aborted: boolean
  readonly reason: unknown
  addEventListener(type: 'abort', listener: () => void, options?: { once?: boolean }): void
  removeEventListener(type: 'abort', listener: () => void): void
}

// The handle type differs between runtimes (number in browsers, Timeout in Node); treat it as opaque.
declare function setTimeout(callback: () => void, delay?: number): unknown
declare function clearTimeout(handle: unknown): void

declare var performance: {
  now(): number
}

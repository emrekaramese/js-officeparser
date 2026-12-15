import type { Limits } from './types'

const MiB = 1024 * 1024

export const DEFAULT_LIMITS: Readonly<Limits> = Object.freeze({
  maxInputBytes: 100 * MiB,
  maxEntries: 10_000,
  maxEntryBytes: 128 * MiB,
  maxTotalBytes: 256 * MiB,
  maxOutputChars: 20_000_000,
  maxBlocks: 1_000_000,
  maxCells: 5_000_000,
  maxXmlDepth: 512,
  maxHeldBytes: 64 * MiB,
  maxRows: 2_000_000,
})

/** Lower limits suggested for Workers and other edge runtimes. */
export const EDGE_LIMITS: Readonly<Limits> = Object.freeze({
  maxInputBytes: 16 * MiB,
  maxEntries: 10_000,
  maxEntryBytes: 16 * MiB,
  maxTotalBytes: 64 * MiB,
  maxOutputChars: 2_000_000,
  maxBlocks: 100_000,
  maxCells: 500_000,
  maxXmlDepth: 512,
  maxHeldBytes: 8 * MiB,
  maxRows: 200_000,
})

/** Exceeding one of these always fails the extraction with LIMIT_EXCEEDED. */
export const SECURITY_LIMIT_KEYS = [
  'maxInputBytes',
  'maxEntries',
  'maxEntryBytes',
  'maxTotalBytes',
  'maxXmlDepth',
  'maxHeldBytes',
] as const

/** Exceeding one of these truncates the output, unless onOutputLimit is 'error'. */
export const OUTPUT_LIMIT_KEYS = ['maxOutputChars', 'maxBlocks', 'maxCells', 'maxRows'] as const

// Readers for the Markdown of the README and of docs/: the tests that run what the pages show find it with these.

/** The part of `text` under the `## heading` line, up to the next `## ` heading; throws when there is none. */
export function section(text: string, heading: string): string {
  const found = text.split(/^## /m).find((s) => s.startsWith(`${heading}\n`))
  if (found === undefined) throw new Error(`no "## ${heading}" section`)
  return found.slice(heading.length + 1)
}

/** The content of the first fenced block of language `lang` in `text`, its last line break included; throws when there is none. */
export function codeBlock(text: string, lang: string): string {
  const literal = lang.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  const block = new RegExp(`^\`\`\`${literal}\\n([\\s\\S]*?)^\`\`\`$`, 'm').exec(text)?.[1]
  if (block === undefined) throw new Error(`no \`\`\`${lang} block`)
  return block
}

/** The trimmed cells of the table line `line`; a '|' inside a cell is written '\|'. */
function cells(line: string): string[] {
  const pieces = line.trim().split(/(?<!\\)\|/)
  // The piece before the first bar is empty, and so is the one after the last bar when the line ends with one.
  return pieces.slice(1, pieces.at(-1)?.trim() === '' ? -1 : undefined).map((cell) => cell.trim())
}

/**
 * The rows of the first Markdown table of `text`, outside fenced code blocks: the trimmed cells of each line that
 * starts with '|' (after its indent, so a table in a list item counts), from the first such line to the first line
 * that does not, without the header line and the rule under it. Throws when there is no table, or when the line under
 * the first one is not a rule.
 */
export function tableRows(text: string): string[][] {
  const lines = text.split('\n')
  const isRow = (line: string | undefined): boolean => line?.trimStart().startsWith('|') ?? false
  let fenced = false
  for (const [first, line] of lines.entries()) {
    if (/^\s*(```|~~~)/.test(line)) fenced = !fenced
    if (fenced || !isRow(line)) continue
    if (!/^\s*\|(?:\s*:?-+:?\s*\|)+\s*$/.test(lines[first + 1] ?? ''))
      throw new Error(`the table at "${line.trim()}" has no rule under its header`)
    let end = first
    while (isRow(lines[end])) end++
    return lines.slice(first + 2, end).map(cells)
  }
  throw new Error('no Markdown table')
}

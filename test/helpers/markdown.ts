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

/**
 * The rows of the first Markdown table of `text`: the trimmed cells of each line that starts with '|', from the
 * first such line to the first line that does not, without the header line and the rule under it.
 */
export function tableRows(text: string): string[][] {
  const lines = text.split('\n')
  const first = lines.findIndex((line) => line.startsWith('|'))
  if (first < 0) return []
  const rows: string[][] = []
  for (let i = first; i < lines.length; i++) {
    const line = lines[i] as string
    if (!line.startsWith('|')) break
    // A '|' inside a cell is written '\|'; the first and the last piece are what lies outside the outer bars.
    rows.push(
      line
        .split(/(?<!\\)\|/)
        .slice(1, -1)
        .map((cell) => cell.trim()),
    )
  }
  return rows.slice(2)
}

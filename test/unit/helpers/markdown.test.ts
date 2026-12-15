import { codeBlock, section, tableRows } from '../../helpers/markdown.ts'

it('section gives the text under a ## heading, up to the next one, and throws without it', () => {
  const text = '# Title\n\n## One\n\nfirst\n\n### Sub\n\nstill one\n\n## Two\n\nsecond\n'
  expect(section(text, 'One')).toBe('\nfirst\n\n### Sub\n\nstill one\n\n')
  expect(section(text, 'Two')).toBe('\nsecond\n')
  expect(() => section(text, 'Three')).toThrow(/no "## Three" section/)
})

it('codeBlock gives the first block of a language, its last line break included, and throws without one', () => {
  const text = '```json\n{}\n```\n\n```js\nconst a = 1\n```\n\n```js\nconst b = 2\n```\n'
  expect(codeBlock(text, 'js')).toBe('const a = 1\n')
  expect(codeBlock(text, 'json')).toBe('{}\n')
  expect(() => codeBlock(text, 'sh')).toThrow(/no ```sh block/)
})

it('tableRows reads the first table outside code blocks, indented or not, and throws without one', () => {
  expect(tableRows('x\n| a | b |\n| - | - |\n| 1 | 2 |\n| 3 \\| 4 | 5 |\ny')).toEqual([
    ['1', '2'],
    ['3 \\| 4', '5'],
  ])
  // A table in a list item, a rule with alignment, a row without its closing bar.
  expect(tableRows('- item\n\n  | a | b |\n  | --- | :-: |\n  | 1 | 2\n')).toEqual([['1', '2']])
  // A table shown inside a code block is not the page's table.
  expect(tableRows('```md\n| x | y |\n| - | - |\n| 0 | 0 |\n```\n| a |\n| --- |\n| 1 |\n')).toEqual([['1']])
  expect(() => tableRows('no table')).toThrow(/no Markdown table/)
  expect(() => tableRows('| a |\n| 1 |\n')).toThrow(/no rule/)
})

# Tables in the text

[Back to the README](../README.md)

A table block has two forms: `rows`, its cells as values, and `text`, one line for each row. The `tableText` option
sets how a row becomes a line. `rows` are the same whatever it is.

- `'tab'`, the default: the cells are joined with a tab character. A cell's text never holds a tab or a line break,
  so nothing is escaped.
- `'pipe'`: the cells are joined with a space, a vertical bar and a space. A vertical bar inside a cell is written with
  a backslash before it, and nothing else is escaped: to split a line, split it at `' | '` and replace each `\|` with
  `|`.
- `'csv'`: the cells are joined with a comma. A cell that holds a comma or a double quote is put in double quotes, and
  each double quote in it is doubled. The quoting only keeps the cells apart: a cell that starts with `=`, `+`, `-` or
  `@` is written as it is, and a spreadsheet program that opens the text as a CSV file can take it for a formula.

In every format a cell's line breaks become one space, an empty cell stays empty between its separators, and the empty
cells at the end of a row are left out. The lines of one table can therefore have different numbers of cells; `rows` is
the rectangular form. A table inside a cell of a Word table or inside a text box is written into that text, its cells
separated by a space, a vertical bar and a space in every format.

## The same table in each format

### tab

```text
Sales

Region	Note	Revenue
North	a | b	1250.5
South	x, y	980
```

### pipe

```text
Sales

Region | Note | Revenue
North | a \| b | 1250.5
South | x, y | 980
```

### csv

```text
Sales

Region,Note,Revenue
North,a | b,1250.5
South,"x, y",980
```

## Columns of a sheet

A sheet's table holds the rows and the columns that have a filled cell. `rowNumbers[i]` and `columnNumbers[j]` give
the Excel row and column of `rows[i][j]`; they skip what is left out: rows and columns without a filled cell and,
unless `include.hidden` is set, hidden ones. `maxCells` counts the rows × columns of the table as it is output, so a
single cell far to the right adds one column, not the columns before it. In a table cut by an output limit, a column
whose filled cells were all in the rows cut off can remain, empty.

## Numbers

In `rows` a number cell is the number stored in the file. In `text` it is written as its number format shows it, for
the parts of a format that this package reads:

- digit placeholders: `0` writes a digit always, `#` and `?` only when there is one, so `00000` writes 501 as `00501`;
- the thousands separator of `#,##0`, written `,`;
- fixed decimals such as `0.00`, written after a `.` and rounded half away from zero on the number's 15 significant
  digits;
- text around the digits: quoted text, a character after a backslash, a currency in brackets such as `[$€-407]`, and
  currency symbols;
- separate sections for negative numbers and for zero, as in `#,##0.00;(#,##0.00)`.

The separators are always `,` and `.`, whatever language the workbook was saved in: a file does not say which separators
its reader saw. Colors write nothing, and neither do the spaces and the fill that line a number up in its cell (`_)` and
`* ` in an accounting format). When the section for negative numbers writes no sign of its own, as the second sections
of `0.00;[Red]0.00` and `#,##0;#,##0`, `text` writes a `-` before the number, where Excel shows the sign only by a
color, if at all. A sign of its own is a hyphen-minus, a minus sign or a dash (`-`, `−`, `‒`, `–`, `—`, `―`, `﹣`, `－`),
parentheses around the number (a `(` before the digits that no `)` closes before them, and a `)` after them that no `(`
after them opens), or `CR` or `DR` as a word in any case; text in parentheses, as in `0;"(USD) "0" (approx.)"`, is not.
Dates and times are ISO text and percentages are written like `56%`.

| Format code               | Number           | Text                 |
| ------------------------- | ---------------- | -------------------- |
| `0.00`                    | 1234.5           | `1234.50`            |
| `#,##0`                   | 1234567          | `1,234,567`          |
| `#,##0.00\ "TL"`          | 1234.5           | `1,234.50 TL`        |
| `"₺"#,##0.00`             | 99.9             | `₺99.90`             |
| `[$€-407] #,##0.00`       | 1234.5           | `€ 1,234.50`         |
| `00000`                   | 501              | `00501`              |
| `#,##0.00;(#,##0.00)`     | -1234.5          | `(1,234.50)`         |
| `0.00;[Red]0.00`          | -1234.1          | `-1234.10`           |
| `#,##0;#,##0`             | -1234            | `-1,234`             |
| `0;"−"0`                  | -5               | `−5`                 |
| `0;0" CR"`                | -5               | `5 CR`               |
| `0;0" (approx.)"`         | -5               | `-5 (approx.)`       |
| `0;"(USD) "0" (approx.)"` | -5               | `-(USD) 5 (approx.)` |
| `0.0" kg"`                | 12.5             | `12.5 kg`            |
| `# ?/?`                   | 0.5              | `0.5`                |
| `_("$"* #,##0.00_)`       | 1234.5           | `$1,234.50`          |
| `#,##0`                   | 1000000000000000 | `1000000000000000`   |

A number whose format uses anything else is written as the plain number, with up to 15 significant digits: fractions,
scientific notation, conditions such as `[>=100]`, a comma that scales the number (`#,##0,`), optional decimals
(`0.0#`), several groups of digits (`000-000`), durations (`[h]:mm`), and the built-in currency and accounting formats
when the file does not write their code. A section without digits, such as `"-"` for zero, also gives the plain
number, so that a value is never hidden. So does a number of 10¹⁵ or more, whatever its format.

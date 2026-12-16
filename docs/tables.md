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

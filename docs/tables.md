# Tables in the text

[Back to the README](../README.md)

A table block has two forms: `rows`, its cells as values, and `text`, one line for each row. The `tableText` option
sets how a row becomes a line. `rows` are the same whatever it is.

- `'tab'`: the cells are joined with a tab character. A cell's text never holds a tab or a line break, so nothing is
  escaped.
- `'pipe'`: the cells are joined with a space, a vertical bar and a space. A vertical bar inside a cell is written with
  a backslash before it.
- `'csv'`: the cells are joined with a comma. A cell that holds a comma or a double quote is put in double quotes, and
  each double quote in it is doubled.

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

# Write paragraphs into cells of a sheet

Write paragraphs made with
[`fpar()`](https://davidgohel.github.io/officer/dev/reference/fpar.md),
each into the cell at its own row and column, in one call. It writes
what
[`sheet_write_data()`](https://davidgohel.github.io/officer/dev/reference/sheet_write_data.md)
writes for one paragraph, and is much faster than one call per cell when
there are many: a table of thousands of cells.

A cell of 'Excel' holds text only: what a paragraph holds that a cell
cannot is left out, with one warning for the call, as with
[`sheet_write_data()`](https://davidgohel.github.io/officer/dev/reference/sheet_write_data.md).

## Usage

``` r
sheet_write_cells(x, value, sheet, rows, cols, fp_c = NULL)
```

## Arguments

- x:

  a workbook made with
  [`read_xlsx()`](https://davidgohel.github.io/officer/dev/reference/read_xlsx.md)

- value:

  a list of paragraphs made with
  [`fpar()`](https://davidgohel.github.io/officer/dev/reference/fpar.md),
  or a
  [`block_list()`](https://davidgohel.github.io/officer/dev/reference/block_list.md)
  of them: one per cell

- sheet:

  the name of a sheet of the workbook

- rows, cols:

  the row and the column of each cell, from 1, as in 'Excel': as many as
  there are paragraphs.

- fp_c:

  `NULL`, one
  [`fp_cell()`](https://davidgohel.github.io/officer/dev/reference/fp_cell.md)
  for every cell, or a list of them, one per cell: the background, the
  borders, the vertical alignment and the text direction of the cell.
  The horizontal alignment is the one of the paragraph
  ([`fp_par()`](https://davidgohel.github.io/officer/dev/reference/fp_par.md)).

## Value

the workbook

## See also

[`sheet_write_data()`](https://davidgohel.github.io/officer/dev/reference/sheet_write_data.md),
[`sheet_merge_cells()`](https://davidgohel.github.io/officer/dev/reference/sheet_merge_cells.md)

## Examples

``` r
library(officer)

wb <- read_xlsx()
sheet <- sheet_names(wb)[1]

bold <- fp_text_lite(bold = TRUE)
paragraphs <- list(
  fpar(ftext("Name", bold)),
  fpar(ftext("Value", bold), fp_p = fp_par(text.align = "right")),
  fpar("alpha"),
  fpar("1.5", fp_p = fp_par(text.align = "right"))
)
framed <- fp_cell(border = fp_border(color = "gray40"))

wb <- sheet_write_cells(
  wb,
  value = paragraphs,
  sheet = sheet,
  rows = c(1, 1, 2, 2),
  cols = c(1, 2, 1, 2),
  fp_c = framed
)
print(wb, target = tempfile(fileext = ".xlsx"))
```

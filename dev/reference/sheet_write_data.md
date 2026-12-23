# Write data to a sheet

Write values into the cells of a sheet, from the cell at `start_row` and
`start_col`. Several calls can write to different places of the same
sheet; a cell written twice keeps the last value.

What can be written:

- a `data.frame`: its names in the first row, then its rows. Numbers,
  dates, date-times and logical values are written as such, so that
  'Excel' can compute with them; the rest as text.

- a `character` vector: one cell per element, down a column, or along a
  row with `direction = "horizontal"`.

- a paragraph made with
  [`fpar()`](https://davidgohel.github.io/officer/dev/reference/fpar.md):
  one cell of formatted text (font, size, colour, bold, italic,
  underline, strikethrough, superscript and subscript).

- a
  [`block_list()`](https://davidgohel.github.io/officer/dev/reference/block_list.md)
  of paragraphs: one cell per paragraph, down a column or along a row.

A missing value gives an empty cell. A date-time is written as R shows
it, in the time zone of its column: 'Excel' has no time zone.

A cell of 'Excel' holds text only. In a paragraph, a line break is
written as the character a cell shows, and a tab as a character the cell
keeps and does not show, 'Excel' having no tab stops; a link and a
bookmark keep their text, and an image, an equation, a field or a
footnote are left out, with a warning; put an image or an equation in a
drawing with
[`sheet_add_drawing()`](https://davidgohel.github.io/officer/dev/reference/sheet_add_drawing.md).
An infinite value is left out the same way.

## Usage

``` r
sheet_write_data(x, value, sheet, start_row = 1L, start_col = 1L, ...)
```

## Arguments

- x:

  a workbook made with
  [`read_xlsx()`](https://davidgohel.github.io/officer/dev/reference/read_xlsx.md)

- value:

  what to write: a `data.frame`, a `character` vector, a
  [`fpar()`](https://davidgohel.github.io/officer/dev/reference/fpar.md)
  or a
  [`block_list()`](https://davidgohel.github.io/officer/dev/reference/block_list.md)

- sheet:

  the name of a sheet of the workbook

- start_row, start_col:

  the row and the column of the first cell, from 1, as in 'Excel'.

- ...:

  method-specific arguments. In particular, `direction = "vertical"`
  (default) or `"horizontal"` is honoured by the `character` and
  `block_list` methods, and `fp_c`, a
  [`fp_cell()`](https://davidgohel.github.io/officer/dev/reference/fp_cell.md),
  by the `fpar` and `block_list` methods: the background, the borders,
  the vertical alignment and the text direction of the cell. The
  horizontal alignment is the one of the paragraph
  ([`fp_par()`](https://davidgohel.github.io/officer/dev/reference/fp_par.md)).
  A border is written as one of the words of 'Excel', which has no
  widths: 'hair', 'thin' (about 0.75 points), 'medium' (1.5) or 'thick'
  (2.25), 'dashed' or 'mediumDashed', 'dotted' or 'double'.

## Value

the workbook

## See also

[`sheet_merge_cells()`](https://davidgohel.github.io/officer/dev/reference/sheet_merge_cells.md),
[`sheet_set_widths()`](https://davidgohel.github.io/officer/dev/reference/sheet_set_widths.md)
and
[`sheet_set_heights()`](https://davidgohel.github.io/officer/dev/reference/sheet_set_heights.md)
to lay out what was written.

## Examples

``` r
# sheet_write_data() is an S3 generic dispatching on `value`:
#   - data.frame
#   - character
#   - fpar
#   - block_list

library(officer)

wb <- read_xlsx()
# drop the template's default sheet so the workbook contains only `demo`
wb <- sheet_remove(wb, sheet = sheet_names(wb)[1])
wb <- add_sheet(wb, label = "demo")

# --- A1:C4  data.frame (tabular write) ----
wb <- sheet_write_data(
  wb,
  sheet = "demo",
  value = head(iris, 3)[, 1:3],
  start_row = 1,
  start_col = 1
)

# --- A6:A8  character, vertical default ----
wb <- sheet_write_data(
  wb,
  sheet = "demo",
  value = c("first", "second", "third"),
  start_row = 6,
  start_col = 1
)

# --- A10:C10  character, horizontal ----
wb <- sheet_write_data(
  wb,
  sheet = "demo",
  value = c("one", "two", "three"),
  direction = "horizontal",
  start_row = 10,
  start_col = 1
)

# --- A12  fpar with rich text in a single cell ----
wb <- sheet_write_data(
  wb,
  sheet = "demo",
  start_row = 12,
  start_col = 1,
  value = fpar(
    ftext("bold ", fp_text(bold = TRUE, color = "red", font.size = 12)),
    ftext("italic ", fp_text(italic = TRUE, color = "blue")),
    ftext("under ", fp_text(underlined = TRUE)),
    ftext("strike ", fp_text(strike = TRUE, color = "#888888")),
    ftext("H", fp_text()),
    ftext("2", fp_text(vertical.align = "subscript")),
    ftext("O  (m", fp_text()),
    ftext("2", fp_text(vertical.align = "superscript")),
    ftext(")", fp_text())
  )
)

# --- A14:A16  block_list of fpars, stacked vertically ----
wb <- sheet_write_data(
  wb,
  sheet = "demo",
  start_row = 14,
  start_col = 1,
  value = block_list(
    fpar(ftext(
      "header row",
      fp_text(bold = TRUE, font.size = 14, color = "#006699")
    )),
    fpar(ftext("middle row", fp_text(italic = TRUE, color = "#222222"))),
    fpar(ftext(
      "final row",
      fp_text(bold = TRUE, color = "darkgreen", font.size = 11)
    ))
  )
)

# --- B14:D14  block_list horizontal, 3 fpars in a row ----
wb <- sheet_write_data(
  wb,
  sheet = "demo",
  start_row = 14,
  start_col = 2,
  direction = "horizontal",
  value = block_list(
    fpar(ftext("left", fp_text(bold = TRUE))),
    fpar(ftext("middle", fp_text(color = "red"))),
    fpar(ftext("right", fp_text(italic = TRUE)))
  )
)

# --- Commentary column (E) via character ---
wb <- sheet_write_data(
  wb,
  sheet = "demo",
  start_row = 1,
  start_col = 5,
  value = c(
    "data.frame -> tabular (iris cols 1-3)",
    "",
    "",
    "character(3) vertical -> A6:A8",
    "",
    "",
    "",
    "character(3) horizontal -> A10:C10",
    "",
    "",
    "fpar with 9 ftext chunks in A12",
    "",
    "",
    "block_list(3) vertical -> A14:A16",
    "",
    "",
    "(B14:D14) block_list horizontal"
  )
)

out <- tempfile(fileext = ".xlsx")
print(wb, target = out)
```

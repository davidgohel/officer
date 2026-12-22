# A cell or a range as a formula refers to it

Form the reference to a cell or a range of cells, such as `$A$2:$A$3`,
preceded by its sheet when one is given, such as `'it''s'!$A$2:$A$3`.
The sheet name is quoted by
[`xlsx_sheet_ref()`](https://davidgohel.github.io/officer/dev/reference/xlsx_sheet_ref.md).

The result is the text of the formula, not escaped for XML: escape it
when writing it into an XML part.

## Usage

``` r
xlsx_range_ref(
  sheet = NULL,
  from_row,
  from_col,
  to_row = from_row,
  to_col = from_col,
  absolute = TRUE
)
```

## Arguments

- sheet:

  a sheet name, or `NULL` for a reference without its sheet.

- from_row, from_col:

  the first cell, its row and column numbers, from 1.

- to_row, to_col:

  the last cell; the first cell when left out, which gives the reference
  of a single cell.

- absolute:

  whether the reference is absolute, with `$`, as a chart wants it.

## Value

a single string.

## See also

Other references in a workbook:
[`xlsx_check_sheet_name()`](https://davidgohel.github.io/officer/dev/reference/xlsx_check_sheet_name.md),
[`xlsx_col_letters()`](https://davidgohel.github.io/officer/dev/reference/xlsx_col_letters.md),
[`xlsx_sheet_ref()`](https://davidgohel.github.io/officer/dev/reference/xlsx_sheet_ref.md)

## Examples

``` r
xlsx_range_ref("Sheet1", 1, 2)
#> [1] "Sheet1!$B$1"
xlsx_range_ref("it's", from_row = 2, from_col = 1, to_row = 3, to_col = 1)
#> [1] "'it''s'!$A$2:$A$3"
xlsx_range_ref(NULL, 2, 1, 3, 2, absolute = FALSE)
#> [1] "A2:B3"
```

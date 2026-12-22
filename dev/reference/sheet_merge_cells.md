# Merge cells of a sheet

Merge a range of cells of a sheet into one. The content of the top left
cell is the one shown. A range that overlaps a merge already made is
refused: a cell belongs to one merge at most.

## Usage

``` r
sheet_merge_cells(x, sheet, ref)
```

## Arguments

- x:

  a workbook made with
  [`read_xlsx()`](https://davidgohel.github.io/officer/dev/reference/read_xlsx.md)

- sheet:

  the name of the sheet

- ref:

  the range, such as `"A1:C1"`;
  [`xlsx_range_ref()`](https://davidgohel.github.io/officer/dev/reference/xlsx_range_ref.md)
  forms one from row and column numbers.

## Value

the workbook

## Examples

``` r
x <- read_xlsx()
x <- sheet_write_data(x, "a title over three columns", sheet = "Feuil1")
x <- sheet_merge_cells(x, sheet = "Feuil1", ref = "A1:C1")
print(x, target = tempfile(fileext = ".xlsx"))
```

# Add a sheet

Add a sheet at the end of a workbook. The new sheet becomes the selected
one.

A new workbook made with
[`read_xlsx()`](https://davidgohel.github.io/officer/dev/reference/read_xlsx.md)
already holds a sheet, "Feuil1": it is kept. Remove it with
[`sheet_remove()`](https://davidgohel.github.io/officer/dev/reference/sheet_remove.md)
if it is not wanted.

The name follows the rules of 'Excel' (see
[`xlsx_check_sheet_name()`](https://davidgohel.github.io/officer/dev/reference/xlsx_check_sheet_name.md)),
and cannot be the name of a sheet of the workbook, whatever its case.

## Usage

``` r
add_sheet(x, label)
```

## Arguments

- x:

  a workbook made with
  [`read_xlsx()`](https://davidgohel.github.io/officer/dev/reference/read_xlsx.md)

- label:

  the name of the sheet

## Value

the workbook

## Examples

``` r
x <- read_xlsx()
x <- add_sheet(x, label = "new sheet")
sheet_names(x)
#> [1] "Feuil1"    "new sheet"
```

# Get the widths of columns of a sheet

Get the widths set on columns of a sheet, in the unit
[`sheet_set_widths()`](https://davidgohel.github.io/officer/dev/reference/sheet_set_widths.md)
takes.

## Usage

``` r
sheet_get_widths(x, sheet, cols, unit = "in")
```

## Arguments

- x:

  a workbook made with
  [`read_xlsx()`](https://davidgohel.github.io/officer/dev/reference/read_xlsx.md)

- sheet:

  the name of the sheet

- cols:

  column numbers, from 1

- unit:

  unit of `widths`, one of "in", "cm" or "mm"

## Value

a numeric vector of the length of `cols`, `NA` where a column has no
width of its own and follows the default of the sheet

## Examples

``` r
x <- read_xlsx()
x <- sheet_set_widths(x, sheet = "Feuil1", cols = 2, widths = 1.5)
sheet_get_widths(x, sheet = "Feuil1", cols = 1:3)
#> [1]  NA 1.5  NA
```

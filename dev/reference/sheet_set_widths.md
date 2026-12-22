# Set the widths of columns of a sheet

Set the widths of columns of a sheet, in inches, centimetres or
millimetres. 'Excel' counts a width in digits of the font of the
workbook, at most 255; the width given is converted, so that a column of
1 inch prints 1 inch wide.

## Usage

``` r
sheet_set_widths(x, sheet, cols, widths, unit = "in")
```

## Arguments

- x:

  a workbook made with
  [`read_xlsx()`](https://davidgohel.github.io/officer/dev/reference/read_xlsx.md)

- sheet:

  the name of the sheet

- cols:

  column numbers, from 1

- widths:

  widths, recycled to the length of `cols`

- unit:

  unit of `widths`, one of "in", "cm" or "mm"

## Value

the workbook

## Examples

``` r
x <- read_xlsx()
x <- sheet_set_widths(x, sheet = "Feuil1", cols = 1:2, widths = c(2, 1))
print(x, target = tempfile(fileext = ".xlsx"))
```

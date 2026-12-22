# Set the heights of rows of a sheet

Set the heights of rows of a sheet, at most 409 points (5.68 inches),
the most 'Excel' takes. A row with no height of its own fits its
content.

## Usage

``` r
sheet_set_heights(x, sheet, rows, heights, unit = "in")
```

## Arguments

- x:

  a workbook made with
  [`read_xlsx()`](https://davidgohel.github.io/officer/dev/reference/read_xlsx.md)

- sheet:

  the name of the sheet

- rows:

  row numbers, from 1

- heights:

  heights, recycled to the length of `rows`

- unit:

  unit of `heights`, one of "in", "cm" or "mm"

## Value

the workbook

## Examples

``` r
x <- read_xlsx()
x <- sheet_set_heights(x, sheet = "Feuil1", rows = 1, heights = 0.5)
print(x, target = tempfile(fileext = ".xlsx"))
```

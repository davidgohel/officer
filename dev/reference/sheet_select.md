# Select a sheet

Make a sheet the one selected, and shown, when the workbook is opened.

## Usage

``` r
sheet_select(x, sheet)
```

## Arguments

- x:

  a workbook made with
  [`read_xlsx()`](https://davidgohel.github.io/officer/dev/reference/read_xlsx.md)

- sheet:

  the name of the sheet

## Value

the workbook

## Examples

``` r
x <- read_xlsx()
first <- sheet_names(x)[1]
x <- add_sheet(x, label = "new sheet")
x <- sheet_select(x, sheet = first)
print(x, target = tempfile(fileext = ".xlsx"))
```

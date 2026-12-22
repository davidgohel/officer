# Read or create an 'Excel' workbook

Read a workbook from an xlsx file, or create a new one when no file is
given: it then holds one empty sheet, named "Feuil1". Write into it with
[`sheet_write_data()`](https://davidgohel.github.io/officer/dev/reference/sheet_write_data.md)
and
[`sheet_add_drawing()`](https://davidgohel.github.io/officer/dev/reference/sheet_add_drawing.md),
then save it with `print(x, target = "file.xlsx")`.

## Usage

``` r
read_xlsx(path = NULL)

# S3 method for class 'rxlsx'
length(x)

# S3 method for class 'rxlsx'
print(x, target = NULL, ...)
```

## Arguments

- path:

  path to an xlsx file; `NULL` for a new workbook.

- x:

  a workbook made with `read_xlsx()`

- target:

  path to the xlsx file to write; without it,
  [`print()`](https://rdrr.io/r/base/print.html) lists the sheets of the
  workbook.

- ...:

  unused

## Value

a workbook, an object of class `rxlsx`.

## Examples

``` r
read_xlsx()
#> xlsx document with 1 sheet(s):
#> [1] "Feuil1"
x <- read_xlsx()
print(x, target = tempfile(fileext = ".xlsx"))
```

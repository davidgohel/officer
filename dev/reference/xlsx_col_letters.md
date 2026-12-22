# The letters of columns

The letters 'Excel' gives to columns: 1 is `"A"`, 27 is `"AA"`, 16384,
the last column of a sheet, is `"XFD"`.

## Usage

``` r
xlsx_col_letters(cols)
```

## Arguments

- cols:

  column numbers, from 1 to 16384.

## Value

a character vector of the length of `cols`.

## See also

Other references in a workbook:
[`xlsx_check_sheet_name()`](https://davidgohel.github.io/officer/dev/reference/xlsx_check_sheet_name.md),
[`xlsx_range_ref()`](https://davidgohel.github.io/officer/dev/reference/xlsx_range_ref.md),
[`xlsx_sheet_ref()`](https://davidgohel.github.io/officer/dev/reference/xlsx_sheet_ref.md)

## Examples

``` r
xlsx_col_letters(c(1, 26, 27, 16384))
#> [1] "A"   "Z"   "AA"  "XFD"
```

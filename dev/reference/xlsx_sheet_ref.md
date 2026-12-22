# A sheet name as a formula refers to it

Quote a sheet name as 'Excel' wants it in a formula: between single
quotes when it holds anything but ASCII letters, digits and `_`, starts
with a digit or could be read as a cell reference, with a single quote
inside the name doubled. A name that needs no quotes is returned as it
is, as 'Excel' writes it.

The result is the text of the formula, not escaped for XML: escape it
when writing it into an XML part.

## Usage

``` r
xlsx_sheet_ref(sheet)
```

## Arguments

- sheet:

  a sheet name, a single string.

## Value

a single string.

## See also

[`xlsx_range_ref()`](https://davidgohel.github.io/officer/dev/reference/xlsx_range_ref.md)
for a reference to cells of the sheet.

Other references in a workbook:
[`xlsx_check_sheet_name()`](https://davidgohel.github.io/officer/dev/reference/xlsx_check_sheet_name.md),
[`xlsx_col_letters()`](https://davidgohel.github.io/officer/dev/reference/xlsx_col_letters.md),
[`xlsx_range_ref()`](https://davidgohel.github.io/officer/dev/reference/xlsx_range_ref.md)

## Examples

``` r
xlsx_sheet_ref("Sheet1")
#> [1] "Sheet1"
xlsx_sheet_ref("my sheet")
#> [1] "'my sheet'"
xlsx_sheet_ref("it's")
#> [1] "'it''s'"
```

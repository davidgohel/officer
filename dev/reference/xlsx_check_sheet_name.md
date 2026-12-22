# Check a sheet name

Check that a name can name a sheet of a workbook, as
[`add_sheet()`](https://davidgohel.github.io/officer/dev/reference/add_sheet.md)
does: not empty, 31 characters at most, none of the characters `*`, `?`,
`/`, `\`, `:`, `[` and `]`, no single quote at its start or its end, and
not `"History"`, which 'Excel' keeps for itself. A name already taken is
checked by
[`add_sheet()`](https://davidgohel.github.io/officer/dev/reference/add_sheet.md),
which knows the workbook: 'Excel' compares names without case.

## Usage

``` r
xlsx_check_sheet_name(name)
```

## Arguments

- name:

  the name to check.

## Value

`name`, invisibly; an error when it cannot name a sheet.

## See also

Other references in a workbook:
[`xlsx_col_letters()`](https://davidgohel.github.io/officer/dev/reference/xlsx_col_letters.md),
[`xlsx_range_ref()`](https://davidgohel.github.io/officer/dev/reference/xlsx_range_ref.md),
[`xlsx_sheet_ref()`](https://davidgohel.github.io/officer/dev/reference/xlsx_sheet_ref.md)

## Examples

``` r
xlsx_check_sheet_name("Results")
try(xlsx_check_sheet_name("a/b"))
#> Error in xlsx_check_sheet_name("a/b") : 
#>   Sheet name "a/b" holds "/".
#> ℹ 'Excel' does not take "[", "]", "*", "?", "/", "\\", and ":" in a sheet name.
```

# Remove a sheet

Remove a sheet, and what it holds, from a workbook. The selected sheet
stays selected; when it is the one removed, the sheet that takes its
place is selected.

## Usage

``` r
sheet_remove(x, sheet)
```

## Arguments

- x:

  a workbook made with
  [`read_xlsx()`](https://davidgohel.github.io/officer/dev/reference/read_xlsx.md)

- sheet:

  the name of the sheet to remove

## Value

the workbook, invisibly

## Examples

``` r
wb <- read_xlsx()
wb <- add_sheet(wb, "kept")
default_name <- sheet_names(wb)[1]
wb <- sheet_remove(wb, sheet = default_name)
print(wb, target = tempfile(fileext = ".xlsx"))
```

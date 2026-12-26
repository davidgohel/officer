# Tabs properties object

create a set of tabulation mark properties object for Word, RTF or
PowerPoint. Results can be used as arguments `tabs` of
[`fp_par()`](https://davidgohel.github.io/officer/dev/reference/fp_par.md)
and will only have effects in Word, RTF or PowerPoint outputs. A
workbook has none: in a cell of 'Excel', a tab is kept as a character
and is not shown.

Once a set of tabulation marks settings is defined, tabulation marks can
be added with
[`run_tab()`](https://davidgohel.github.io/officer/dev/reference/run_tab.md)
inside a call to
[`fpar()`](https://davidgohel.github.io/officer/dev/reference/fpar.md)
or with `\t` within 'flextable' content.

## Usage

``` r
fp_tabs(...)
```

## Arguments

- ...:

  [fp_tab](https://davidgohel.github.io/officer/dev/reference/fp_tab.md)
  objects

## Decimal tabs in a table cell

'Word' does not treat a decimal tab the same way in a table cell and in
a paragraph of the body. To align numbers on their decimal mark in the
cells of a table:

- if the decimal tab is the only tab of the cell, do not add a
  tabulation mark: 'Word' aligns the number by itself. With a tabulation
  mark before it, the number is no longer aligned.

- if the cell has several tabs, add one tabulation mark per tab, as in a
  paragraph: `"\t12.5\t(3.25)"` for two decimal tabs.

'PowerPoint' always needs the tabulation mark, in a table cell as in a
paragraph: a number without one is not aligned. With a single decimal
tab, the same content cannot be right in both 'Word' and 'PowerPoint'.

In all cases the paragraph must be left aligned. This matters for a
'flextable', where numeric columns are right aligned by default.

In a paragraph of the body, a tabulation mark is always needed.

## See also

Other functions for defining formatting properties:
[`fp_border()`](https://davidgohel.github.io/officer/dev/reference/fp_border.md),
[`fp_cell()`](https://davidgohel.github.io/officer/dev/reference/fp_cell.md),
[`fp_cell_lite()`](https://davidgohel.github.io/officer/dev/reference/fp_cell_lite.md),
[`fp_par()`](https://davidgohel.github.io/officer/dev/reference/fp_par.md),
[`fp_tab()`](https://davidgohel.github.io/officer/dev/reference/fp_tab.md),
[`fp_text()`](https://davidgohel.github.io/officer/dev/reference/fp_text.md)

## Examples

``` r
z <- fp_tabs(
  fp_tab(pos = 0.4, style = "decimal"),
  fp_tab(pos = 1, style = "decimal")
)
fpar(
  run_tab(), ftext("88."),
  run_tab(), ftext("987.45"),
  fp_p = fp_par(
    tabs = z
  )
)
#> $chunks
#> $chunks[[1]]
#> list()
#> attr(,"class")
#> [1] "run_tab" "run"    
#> 
#> $chunks[[2]]
#> text: 88.
#> format:
#> NULL
#> 
#> $chunks[[3]]
#> list()
#> attr(,"class")
#> [1] "run_tab" "run"    
#> 
#> $chunks[[4]]
#> text: 987.45
#> format:
#> NULL
#> 
#> 
#> $fp_p
#>                     values
#> text.align            left
#> padding.top              0
#> padding.bottom           0
#> padding.left             0
#> padding.right            0
#> shading.color  transparent
#> borders:
#>        width color style
#> top        0 black solid
#> bottom     0 black solid
#> left       0 black solid
#> right      0 black solid
#> 
#> $fp_t
#>   font.size italic bold underlined strike color shading fontname fontname_cs
#> 1        NA     NA   NA         NA     NA    NA      NA       NA          NA
#>   fontname_eastasia fontname.hansi vertical_align hidden
#> 1                NA             NA       baseline  FALSE
#> 
#> attr(,"class")
#> [1] "fpar"  "block"
```

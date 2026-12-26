# Cell formatting properties that set only what they are given

Create a
[`fp_cell()`](https://davidgohel.github.io/officer/dev/reference/fp_cell.md)
object where nothing is set by default: what is not given is left as it
was. Used in `flextable::style()`, it changes only the properties given,
where
[`fp_cell()`](https://davidgohel.github.io/officer/dev/reference/fp_cell.md)
also resets the others to its defaults.

## Usage

``` r
fp_cell_lite(
  border = NULL,
  border.bottom = NULL,
  border.left = NULL,
  border.top = NULL,
  border.right = NULL,
  vertical.align = NA,
  margin = NA,
  margin.bottom = NA,
  margin.top = NA,
  margin.left = NA,
  margin.right = NA,
  background.color = NA,
  text.direction = NA
)
```

## Arguments

- border:

  shortcut for all borders.

- border.bottom, border.left, border.top, border.right:

  [`fp_border()`](https://davidgohel.github.io/officer/dev/reference/fp_border.md)
  for borders.

- vertical.align:

  cell content vertical alignment - a single character value, expected
  value is one of "center" or "top" or "bottom"

- margin:

  shortcut for all margins.

- margin.bottom, margin.top, margin.left, margin.right:

  cell margins - 0 or positive integer value.

- background.color:

  cell background color - a single character value specifying a valid
  color (e.g. "#000000" or "black").

- text.direction:

  cell text rotation - a single character value, expected value is one
  of "lrtb", "tbrl", "btlr".

## See also

[`fp_text_lite()`](https://davidgohel.github.io/officer/dev/reference/fp_text.md),
[`fp_par_lite()`](https://davidgohel.github.io/officer/dev/reference/fp_par.md)

Other functions for defining formatting properties:
[`fp_border()`](https://davidgohel.github.io/officer/dev/reference/fp_border.md),
[`fp_cell()`](https://davidgohel.github.io/officer/dev/reference/fp_cell.md),
[`fp_par()`](https://davidgohel.github.io/officer/dev/reference/fp_par.md),
[`fp_tab()`](https://davidgohel.github.io/officer/dev/reference/fp_tab.md),
[`fp_tabs()`](https://davidgohel.github.io/officer/dev/reference/fp_tabs.md),
[`fp_text()`](https://davidgohel.github.io/officer/dev/reference/fp_text.md)

## Examples

``` r
fp_cell_lite(background.color = "yellow")
#> background-clip: padding-box;background-color:rgba(255,255,0,1.00);
```

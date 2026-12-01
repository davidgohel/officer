# 'Word' page layout

Get page width, page height and margins (in inches), and the size of the
body of the page, where text and tables go. For an `rdocx` object, the
values are those of the section where the cursor is. A section made with
[`prop_section()`](https://davidgohel.github.io/officer/dev/reference/prop_section.md),
or the default section of an RTF document made with
[`rtf_doc()`](https://davidgohel.github.io/officer/dev/reference/rtf_doc.md),
can be measured too.

The body is the page without its margins (and the gutter): it is the
room that a table split into pages can take, see for example
`flextable::split_to_pages()`. Page headers and footers are drawn in the
margins; if a page header is higher than the top margin, 'Word' moves
the body down and the body is smaller than measured here. With several
section columns, each column is narrower than the body.

## Usage

``` r
docx_dim(x)
```

## Arguments

- x:

  an `rdocx` object, a
  [`prop_section()`](https://davidgohel.github.io/officer/dev/reference/prop_section.md)
  object or an `rtf` object made with
  [`rtf_doc()`](https://davidgohel.github.io/officer/dev/reference/rtf_doc.md).

## Value

a list with `page` (width and height), `landscape`, `margins` (top,
bottom, left, right, header, footer) and `body` (width and height), in
inches.

## See also

Other functions for Word document informations:
[`doc_properties()`](https://davidgohel.github.io/officer/dev/reference/doc_properties.md),
[`docx_bookmarks()`](https://davidgohel.github.io/officer/dev/reference/docx_bookmarks.md),
[`length.rdocx()`](https://davidgohel.github.io/officer/dev/reference/length.rdocx.md),
[`set_doc_properties()`](https://davidgohel.github.io/officer/dev/reference/set_doc_properties.md),
[`styles_info()`](https://davidgohel.github.io/officer/dev/reference/styles_info.md)

## Examples

``` r
docx_dim(read_docx())
#> $page
#>     width    height 
#>  8.263889 11.694444 
#> 
#> $landscape
#> [1] FALSE
#> 
#> $margins
#>       top    bottom      left     right    header    footer 
#> 0.9840278 0.9840278 0.9840278 0.9840278 0.4916667 0.4916667 
#> 
#> $body
#>    width   height 
#> 6.295833 9.726389 
#> 

# a landscape section
sec <- prop_section(page_size = page_size(orient = "landscape"))
docx_dim(sec)$body
#>  width height 
#>  9.725  6.300 
```

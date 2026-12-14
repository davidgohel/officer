# Get Word content in a data.frame

read content of a Word document and return a data.frame representing the
document.

## Usage

``` r
docx_summary(x, preserve = FALSE, remove_fields = FALSE, detailed = FALSE)
```

## Arguments

- x:

  an rdocx object

- preserve:

  If `FALSE` (default), text in table cells is collapsed into a single
  line. If `TRUE`, line breaks in table cells are preserved as a "\n"
  character. This feature is adapted from
  `docxtractr::docx_extract_tbl()` published under a [MIT
  licensed](https://github.com/hrbrmstr/docxtractr/blob/master/LICENSE)
  in the 'docxtractr' package by Bob Rudis.

- remove_fields:

  if TRUE, prevent field codes from appearing in the returned
  data.frame.

- detailed:

  Should run-level information be included in the dataframe? Defaults to
  `FALSE`. If `TRUE`, the dataframe contains detailed information about
  each run (text formatting, images, hyperlinks, etc.) instead of
  collapsing content at the paragraph level. When `FALSE`, run-level
  information such as images, hyperlinks, and text formatting is not
  available since data is aggregated at the paragraph level.

## Value

A data.frame with the following columns depending on the value of
`detailed`:

When `detailed = FALSE` (default), the data.frame contains:

- `doc_index`: Document element index (integer).

- `para_id`: Unique paragraph id (character), can be used to make a join
  with the `para_id` column of
  [`docx_comments()`](https://davidgohel.github.io/officer/dev/reference/docx_comments.md)
  results. `NA` when the paragraph has no id, e.g. in documents not
  produced by 'Word'.

- `content_type`: Type of content: "paragraph" or "table cell"
  (character).

- `style_name`: Name of the paragraph style (character).

- `text`: Collapsed text content of the paragraph or cell (character).

- `table_index`: Index of the table (integer). `NA` for non-table
  content.

- `row_id`: Row position in table (integer). `NA` for non-table content.

- `cell_id`: Cell position in table row (integer). `NA` for non-table
  content.

- `is_header`: Whether the row is a table header (logical). `NA` for
  non-table content.

- `row_span`: Number of rows spanned by the cell (integer). `0` for
  merged cells. `NA` for non-table content.

- `col_span`: Number of columns spanned by the cell (integer). `0` for
  merged cells. `NA` for non-table content.

- `table_stylename`: Name of the table style (character). `NA` for
  non-table content.

When `detailed = TRUE`, the data.frame contains additional run-level
information:

- `run_index`: Index of the run within the paragraph (integer).

- `run_content_index`: Index of content element within the run
  (integer).

- `run_content_text`: Text content of the run element (character).

- `image_path`: Path to embedded image stored in the temporary directory
  associated with the rdocx object (character). Images should be copied
  to a permanent location before closing the R session if needed.

- `field_code`: Field code content (character).

- `footnote_text`: Footnote text content (character).

- `link`: Hyperlink URL (character).

- `link_to_bookmark`: Internal bookmark anchor name for hyperlinks
  (character).

- `bookmark_start`: Names of the bookmarks starting on this paragraph
  (values are concatenated with '\|').

- `character_stylename`: Name of the character/run style (character).

- `sz`: Font size in half-points (integer).

- `sz_cs`: Complex script font size in half-points (integer).

- `font_family_ascii`: Font family for ASCII characters (character).

- `font_family_eastasia`: Font family for East Asian characters
  (character).

- `font_family_hansi`: Font family for high ANSI characters (character).

- `font_family_cs`: Font family for complex script characters
  (character).

- `bold`: Whether the run is bold (logical).

- `italic`: Whether the run is italic (logical).

- `underline`: Whether the run is underlined (logical).

- `color`: Text color in hexadecimal format (character).

- `shading`: Shading pattern (character).

- `shading_color`: Shading foreground color (character).

- `shading_fill`: Shading background fill color (character).

- `keep_with_next`: Whether paragraph should stay with next (logical).

- `align`: Paragraph alignment (character).

- `level`: Numbering level (integer). `NA` if not a numbered list.

- `num_id`: Numbering definition ID (integer). `NA` if not a numbered
  list.

## Note

Documents included with
[`body_add_docx()`](https://davidgohel.github.io/officer/dev/reference/body_add_docx.md)
will not be accessible in the results.

## Examples

``` r
library(officer)

example_docx <- system.file(
  package = "officer",
  "doc_examples/example.docx"
)
doc <- read_docx(example_docx)

docx_summary(doc)
#>    doc_index  para_id content_type     style_name
#> 1          1 4248496C    paragraph      heading 1
#> 2          2 6A358887    paragraph           <NA>
#> 3          3 22C38A25    paragraph      heading 1
#> 4          4 0358E421    paragraph List Paragraph
#> 5          5 70C2F11E    paragraph List Paragraph
#> 6          6 429784E2    paragraph List Paragraph
#> 7          7 49D1AAF7    paragraph      heading 2
#> 8          8 2F68EB53    paragraph List Paragraph
#> 9          9 6718A3AB    paragraph List Paragraph
#> 10        10 374BD321    paragraph List Paragraph
#> 11        11 416A8B25    paragraph           <NA>
#> 12        12 0B98AFE8    paragraph           <NA>
#> 13        13 7BA11984    paragraph      heading 2
#> 14        14 6E5CCCAB    paragraph           <NA>
#> 15        15 7924B5BA    paragraph           <NA>
#> 16        16 105C9948   table cell           <NA>
#> 17        17 4B712A9C   table cell           <NA>
#> 18        18 4F7C7923   table cell           <NA>
#> 19        19 75402514   table cell           <NA>
#> 20        20 0AA8CF0C   table cell           <NA>
#> 21        21 07F46688   table cell           <NA>
#> 22        22 058EDA18   table cell           <NA>
#> 23        23 529A35E8   table cell           <NA>
#> 24        24 0112F740   table cell           <NA>
#> 25        25 4FA4104A   table cell           <NA>
#> 26        26 6411D002   table cell           <NA>
#> 27        27 4BE8A109   table cell           <NA>
#> 28        28 3676B9DA   table cell           <NA>
#> 29        29 03C4A309   table cell           <NA>
#> 30        30 6742B786   table cell           <NA>
#> 31        31 058788C5   table cell           <NA>
#> 32        32 3B968F0F   table cell           <NA>
#> 33        33 502FD7C0   table cell           <NA>
#> 34        34 5674C826   table cell           <NA>
#> 35        35 592F4D1E   table cell           <NA>
#> 36        36 5A8BE950   table cell           <NA>
#> 37        37 448288CA   table cell           <NA>
#> 38        38 06AE66A5   table cell           <NA>
#> 39        39 22CBAAC4   table cell           <NA>
#> 40        40 7A62E4DC   table cell           <NA>
#> 41        41 3EF2CCF3   table cell           <NA>
#> 42        42 03AD5807   table cell           <NA>
#> 43        43 7F987E3C   table cell           <NA>
#> 44        44 182FB64A   table cell           <NA>
#> 45        45 7970FD56   table cell           <NA>
#> 46        46 7EB3BEE1   table cell           <NA>
#> 47        47 5A3B1DFD   table cell           <NA>
#> 48        48 28FA48C8   table cell           <NA>
#> 49        49 24C6DA47   table cell           <NA>
#> 50        50 7BB0A36A   table cell           <NA>
#> 51        51 6241A0F7   table cell           <NA>
#> 52        52 0AC90896   table cell           <NA>
#> 53        53 5D5B28B3   table cell           <NA>
#> 54        54 0D353C70   table cell           <NA>
#> 55        55 460CBC23   table cell           <NA>
#> 56        56 719A586A   table cell           <NA>
#> 57        57 493EC235   table cell           <NA>
#> 58        58 07AD5415   table cell           <NA>
#> 59        59 74CD3ED9   table cell           <NA>
#> 60        60 00F0FDA0   table cell           <NA>
#> 61        61 383EA117   table cell           <NA>
#> 62        62 55B6D183   table cell           <NA>
#> 63        63 4E9DE916   table cell           <NA>
#> 64        64 3FC8AA5E   table cell           <NA>
#> 65        65 003DAE59    paragraph           <NA>
#> 66        66 59564D72    paragraph           <NA>
#>                                                                       text
#> 1                                                                  Title 1
#> 2                Lorem ipsum dolor sit amet, consectetur adipiscing elit. 
#> 3                                                                  Title 2
#> 4                                                       Quisque tristique 
#> 5                                                Augue nisi, et convallis 
#> 6                                                      Sapien mollis nec. 
#> 7                                                              Sub title 1
#> 8                                                       Quisque tristique 
#> 9                                                Augue nisi, et convallis 
#> 10                                                     Sapien mollis nec. 
#> 11                                                                        
#> 12          Phasellus nec nunc vitae nulla interdum volutpat eu ac massa. 
#> 13                                                             Sub title 2
#> 14 Morbi rhoncus sapien sit amet leo eleifend, vel fermentum nisi mattis. 
#> 15                                                                        
#> 16                                                                  Petals
#> 17                                                               Internode
#> 18                                                                   Sepal
#> 19                                                                   Bract
#> 20                                                             5,621498349
#> 21                                                             2,462106579
#> 22                                                              18,2034091
#> 23                                                             4,994616997
#> 24                                                                      AA
#> 25                                                             2,429320759
#> 26                                                             17,65204912
#> 27                                                             4,767504884
#> 28                                                                    <NA>
#> 29                                                                     AAA
#> 30                                                              25,9242382
#> 31                                                             2,066051345
#> 32                                                             18,37915478
#> 33                                                             6,489375001
#> 34                                                             25,21130805
#> 35                                                             2,901582763
#> 36                                                             17,31304737
#> 37                                                             17,07215724
#> 38                                                              18,2902189
#> 39                                                               5,7858682
#> 40                                                             25,52433147
#> 41                                                             2,655642742
#> 42                                                                    <NA>
#> 43                                                             5,645575295
#> 44                                                             Merged cell
#> 45                                                             2,278691288
#> 46                                                                    <NA>
#> 47                                                             4,828953215
#> 48                                                                    <NA>
#> 49                                                             2,238467716
#> 50                                                             19,87376227
#> 51                                                             6,783500773
#> 52                                                                    <NA>
#> 53                                                             2,202762147
#> 54                                                             19,85326662
#> 55                                                             5,395076839
#> 56                                                                    <NA>
#> 57                                                             2,538375992
#> 58                                                             19,56545356
#> 59                                                             4,683617783
#> 60                                                              29,2459239
#> 61                                                             2,601945544
#> 62                                                             18,95335451
#> 63                                                                    Note
#> 64                                                           New line note
#> 65                                                                        
#> 66                                                                        
#>    table_index row_id cell_id is_header row_span col_span table_stylename
#> 1           NA     NA      NA        NA       NA       NA            <NA>
#> 2           NA     NA      NA        NA       NA       NA            <NA>
#> 3           NA     NA      NA        NA       NA       NA            <NA>
#> 4           NA     NA      NA        NA       NA       NA            <NA>
#> 5           NA     NA      NA        NA       NA       NA            <NA>
#> 6           NA     NA      NA        NA       NA       NA            <NA>
#> 7           NA     NA      NA        NA       NA       NA            <NA>
#> 8           NA     NA      NA        NA       NA       NA            <NA>
#> 9           NA     NA      NA        NA       NA       NA            <NA>
#> 10          NA     NA      NA        NA       NA       NA            <NA>
#> 11          NA     NA      NA        NA       NA       NA            <NA>
#> 12          NA     NA      NA        NA       NA       NA            <NA>
#> 13          NA     NA      NA        NA       NA       NA            <NA>
#> 14          NA     NA      NA        NA       NA       NA            <NA>
#> 15          NA     NA      NA        NA       NA       NA            <NA>
#> 16           1      1       1      TRUE        1        1   Light Shading
#> 17           1      1       2      TRUE        1        1   Light Shading
#> 18           1      1       3      TRUE        1        1   Light Shading
#> 19           1      1       4      TRUE        1        1   Light Shading
#> 20           1      2       1     FALSE        1        2   Light Shading
#> 21           1      2       3     FALSE        1        2   Light Shading
#> 22           1      2       4     FALSE        1        2   Light Shading
#> 23           1      3       1     FALSE        1        1   Light Shading
#> 24           1      3       2     FALSE        2        1   Light Shading
#> 25           1      3       3     FALSE        1        1   Light Shading
#> 26           1      3       4     FALSE        1        1   Light Shading
#> 27           1      4       1     FALSE        1        1   Light Shading
#> 28           1      4       2     FALSE        0        1   Light Shading
#> 29           1      4       3     FALSE        1        2   Light Shading
#> 30           1      5       1     FALSE        1        2   Light Shading
#> 31           1      5       3     FALSE        1        1   Light Shading
#> 32           1      5       4     FALSE        1        1   Light Shading
#> 33           1      6       1     FALSE        1        1   Light Shading
#> 34           1      6       2     FALSE        1        1   Light Shading
#> 35           1      6       3     FALSE        1        1   Light Shading
#> 36           1      6       4     FALSE        1        1   Light Shading
#> 37           1      6       4     FALSE        1        1   Light Shading
#> 38           1      6       4     FALSE        3        1   Light Shading
#> 39           1      7       1     FALSE        1        1   Light Shading
#> 40           1      7       2     FALSE        1        1   Light Shading
#> 41           1      7       3     FALSE        1        1   Light Shading
#> 42           1      7       4     FALSE        0        1   Light Shading
#> 43           1      8       1     FALSE        1        1   Light Shading
#> 44           1      8       2     FALSE        4        1   Light Shading
#> 45           1      8       3     FALSE        1        1   Light Shading
#> 46           1      8       4     FALSE        0        1   Light Shading
#> 47           1      9       1     FALSE        1        1   Light Shading
#> 48           1      9       2     FALSE        0        1   Light Shading
#> 49           1      9       3     FALSE        1        1   Light Shading
#> 50           1      9       4     FALSE        1        1   Light Shading
#> 51           1     10       1     FALSE        1        1   Light Shading
#> 52           1     10       2     FALSE        0        1   Light Shading
#> 53           1     10       3     FALSE        1        1   Light Shading
#> 54           1     10       4     FALSE        1        1   Light Shading
#> 55           1     11       1     FALSE        1        1   Light Shading
#> 56           1     11       2     FALSE        0        1   Light Shading
#> 57           1     11       3     FALSE        1        1   Light Shading
#> 58           1     11       4     FALSE        1        1   Light Shading
#> 59           1     12       1     FALSE        1        1   Light Shading
#> 60           1     12       2     FALSE        1        1   Light Shading
#> 61           1     12       3     FALSE        1        1   Light Shading
#> 62           1     12       4     FALSE        1        1   Light Shading
#> 63           1     13       1     FALSE        1        4   Light Shading
#> 64           1     13       4     FALSE        1        4   Light Shading
#> 65          NA     NA      NA        NA       NA       NA            <NA>
#> 66          NA     NA      NA        NA       NA       NA            <NA>

docx_summary(doc, detailed = TRUE)
#>     doc_index  para_id content_type run_index run_content_index
#> 1           1 4248496C    paragraph         1                 1
#> 2           1 4248496C    paragraph         2                 1
#> 3           2 6A358887    paragraph         1                 1
#> 4           2 6A358887    paragraph         2                 1
#> 5           2 6A358887    paragraph         3                 1
#> 6           2 6A358887    paragraph         4                 1
#> 7           2 6A358887    paragraph         5                 1
#> 8           2 6A358887    paragraph         6                 1
#> 9           2 6A358887    paragraph         7                 1
#> 10          2 6A358887    paragraph         8                 1
#> 11          2 6A358887    paragraph         9                 1
#> 12          2 6A358887    paragraph        10                 1
#> 13          2 6A358887    paragraph        11                 1
#> 14          2 6A358887    paragraph        12                 1
#> 15          2 6A358887    paragraph        13                 1
#> 16          3 22C38A25    paragraph         1                 1
#> 17          3 22C38A25    paragraph         2                 1
#> 18          4 0358E421    paragraph         1                 1
#> 19          4 0358E421    paragraph         2                 1
#> 20          5 70C2F11E    paragraph         1                 1
#> 21          5 70C2F11E    paragraph         2                 1
#> 22          5 70C2F11E    paragraph         3                 1
#> 23          5 70C2F11E    paragraph         4                 1
#> 24          5 70C2F11E    paragraph         5                 1
#> 25          5 70C2F11E    paragraph         6                 1
#> 26          5 70C2F11E    paragraph         7                 1
#> 27          6 429784E2    paragraph         1                 1
#> 28          6 429784E2    paragraph         2                 1
#> 29          7 49D1AAF7    paragraph         1                 1
#> 30          7 49D1AAF7    paragraph         2                 1
#> 31          7 49D1AAF7    paragraph         3                 1
#> 32          7 49D1AAF7    paragraph         4                 1
#> 33          8 2F68EB53    paragraph         1                 1
#> 34          8 2F68EB53    paragraph         2                 1
#> 35          9 6718A3AB    paragraph         1                 1
#> 36          9 6718A3AB    paragraph         2                 1
#> 37          9 6718A3AB    paragraph         3                 1
#> 38          9 6718A3AB    paragraph         4                 1
#> 39          9 6718A3AB    paragraph         5                 1
#> 40          9 6718A3AB    paragraph         6                 1
#> 41         10 374BD321    paragraph         1                 1
#> 42         11 416A8B25    paragraph        NA                 1
#> 43         12 0B98AFE8    paragraph         1                 1
#> 44         12 0B98AFE8    paragraph         2                 1
#> 45         12 0B98AFE8    paragraph         3                 1
#> 46         12 0B98AFE8    paragraph         4                 1
#> 47         12 0B98AFE8    paragraph         5                 1
#> 48         12 0B98AFE8    paragraph         6                 1
#> 49         12 0B98AFE8    paragraph         7                 1
#> 50         12 0B98AFE8    paragraph         8                 1
#> 51         12 0B98AFE8    paragraph         9                 1
#> 52         12 0B98AFE8    paragraph        10                 1
#> 53         13 7BA11984    paragraph         1                 1
#> 54         13 7BA11984    paragraph         2                 1
#> 55         13 7BA11984    paragraph         3                 1
#> 56         13 7BA11984    paragraph         4                 1
#> 57         14 6E5CCCAB    paragraph         1                 1
#> 58         14 6E5CCCAB    paragraph         2                 1
#> 59         14 6E5CCCAB    paragraph         3                 1
#> 60         14 6E5CCCAB    paragraph         4                 1
#> 61         14 6E5CCCAB    paragraph         5                 1
#> 62         14 6E5CCCAB    paragraph         6                 1
#> 63         14 6E5CCCAB    paragraph         7                 1
#> 64         14 6E5CCCAB    paragraph         8                 1
#> 65         14 6E5CCCAB    paragraph         9                 1
#> 66         14 6E5CCCAB    paragraph        10                 1
#> 67         14 6E5CCCAB    paragraph        11                 1
#> 68         14 6E5CCCAB    paragraph        12                 1
#> 69         14 6E5CCCAB    paragraph        13                 1
#> 70         14 6E5CCCAB    paragraph        14                 1
#> 71         14 6E5CCCAB    paragraph        15                 1
#> 72         14 6E5CCCAB    paragraph        16                 1
#> 73         14 6E5CCCAB    paragraph        17                 1
#> 74         14 6E5CCCAB    paragraph        18                 1
#> 75         14 6E5CCCAB    paragraph        19                 1
#> 76         15 7924B5BA    paragraph        NA                 1
#> 77         16 105C9948   table cell         1                 1
#> 78         17 4B712A9C   table cell         1                 1
#> 79         18 4F7C7923   table cell         1                 1
#> 80         19 75402514   table cell         1                 1
#> 81         20 0AA8CF0C   table cell         1                 1
#> 82         21 07F46688   table cell         1                 1
#> 83         22 058EDA18   table cell         1                 1
#> 84         23 529A35E8   table cell         1                 1
#> 85         24 0112F740   table cell         1                 1
#> 86         25 4FA4104A   table cell         1                 1
#> 87         26 6411D002   table cell         1                 1
#> 88         27 4BE8A109   table cell         1                 1
#> 89         28 3676B9DA   table cell        NA                 1
#> 90         29 03C4A309   table cell         1                 1
#> 91         30 6742B786   table cell         1                 1
#> 92         31 058788C5   table cell         1                 1
#> 93         32 3B968F0F   table cell         1                 1
#> 94         33 502FD7C0   table cell         1                 1
#> 95         34 5674C826   table cell         1                 1
#> 96         35 592F4D1E   table cell         1                 1
#> 97         36 5A8BE950   table cell         1                 1
#> 98         37 448288CA   table cell         1                 1
#> 99         38 06AE66A5   table cell         1                 1
#> 100        39 22CBAAC4   table cell         1                 1
#> 101        40 7A62E4DC   table cell         1                 1
#> 102        41 3EF2CCF3   table cell         1                 1
#> 103        42 03AD5807   table cell        NA                 1
#> 104        43 7F987E3C   table cell         1                 1
#> 105        44 182FB64A   table cell         1                 1
#> 106        44 182FB64A   table cell         2                 1
#> 107        44 182FB64A   table cell         3                 1
#> 108        45 7970FD56   table cell         1                 1
#> 109        46 7EB3BEE1   table cell        NA                 1
#> 110        47 5A3B1DFD   table cell         1                 1
#> 111        48 28FA48C8   table cell        NA                 1
#> 112        49 24C6DA47   table cell         1                 1
#> 113        50 7BB0A36A   table cell         1                 1
#> 114        51 6241A0F7   table cell         1                 1
#> 115        52 0AC90896   table cell        NA                 1
#> 116        53 5D5B28B3   table cell         1                 1
#> 117        54 0D353C70   table cell         1                 1
#> 118        55 460CBC23   table cell         1                 1
#> 119        56 719A586A   table cell        NA                 1
#> 120        57 493EC235   table cell         1                 1
#> 121        58 07AD5415   table cell         1                 1
#> 122        59 74CD3ED9   table cell         1                 1
#> 123        60 00F0FDA0   table cell         1                 1
#> 124        61 383EA117   table cell         1                 1
#> 125        62 55B6D183   table cell         1                 1
#> 126        63 4E9DE916   table cell         1                 1
#> 127        64 3FC8AA5E   table cell         1                 1
#> 128        65 003DAE59    paragraph        NA                 1
#> 129        66 59564D72    paragraph        NA                 1
#>        run_content_text image_path field_code footnote_text link
#> 1                 Title       <NA>       <NA>               <NA>
#> 2                     1       <NA>       <NA>               <NA>
#> 3          Lorem ipsum        <NA>       <NA>               <NA>
#> 4                 dolor       <NA>       <NA>               <NA>
#> 5                             <NA>       <NA>               <NA>
#> 6                   sit       <NA>       <NA>               <NA>
#> 7                             <NA>       <NA>               <NA>
#> 8                  amet       <NA>       <NA>               <NA>
#> 9                    ,        <NA>       <NA>               <NA>
#> 10          consectetur       <NA>       <NA>               <NA>
#> 11                            <NA>       <NA>               <NA>
#> 12           adipiscing       <NA>       <NA>               <NA>
#> 13                            <NA>       <NA>               <NA>
#> 14                 elit       <NA>       <NA>               <NA>
#> 15                   .        <NA>       <NA>               <NA>
#> 16                Title       <NA>       <NA>               <NA>
#> 17                    2       <NA>       <NA>               <NA>
#> 18              Quisque       <NA>       <NA>               <NA>
#> 19           tristique        <NA>       <NA>               <NA>
#> 20                    A       <NA>       <NA>               <NA>
#> 21                 ugue       <NA>       <NA>               <NA>
#> 22                            <NA>       <NA>               <NA>
#> 23                 nisi       <NA>       <NA>               <NA>
#> 24                , et        <NA>       <NA>               <NA>
#> 25            convallis       <NA>       <NA>               <NA>
#> 26                            <NA>       <NA>               <NA>
#> 27                    S       <NA>       <NA>               <NA>
#> 28   apien mollis nec.        <NA>       <NA>               <NA>
#> 29                  Sub       <NA>       <NA>               <NA>
#> 30                            <NA>       <NA>               <NA>
#> 31                title       <NA>       <NA>               <NA>
#> 32                    1       <NA>       <NA>               <NA>
#> 33              Quisque       <NA>       <NA>               <NA>
#> 34           tristique        <NA>       <NA>               <NA>
#> 35                Augue       <NA>       <NA>               <NA>
#> 36                            <NA>       <NA>               <NA>
#> 37                 nisi       <NA>       <NA>               <NA>
#> 38                , et        <NA>       <NA>               <NA>
#> 39            convallis       <NA>       <NA>               <NA>
#> 40                            <NA>       <NA>               <NA>
#> 41  Sapien mollis nec.        <NA>       <NA>               <NA>
#> 42                 <NA>       <NA>       <NA>               <NA>
#> 43            Phasellus       <NA>       <NA>               <NA>
#> 44      nec nunc vitae        <NA>       <NA>               <NA>
#> 45                nulla       <NA>       <NA>               <NA>
#> 46                            <NA>       <NA>               <NA>
#> 47             interdum       <NA>       <NA>               <NA>
#> 48                            <NA>       <NA>               <NA>
#> 49             volutpat       <NA>       <NA>               <NA>
#> 50                  eu        <NA>       <NA>               <NA>
#> 51                   ac       <NA>       <NA>               <NA>
#> 52              massa.        <NA>       <NA>               <NA>
#> 53                  Sub       <NA>       <NA>               <NA>
#> 54                            <NA>       <NA>               <NA>
#> 55                title       <NA>       <NA>               <NA>
#> 56                    2       <NA>       <NA>               <NA>
#> 57       Morbi rhoncus        <NA>       <NA>               <NA>
#> 58               sapien       <NA>       <NA>               <NA>
#> 59                            <NA>       <NA>               <NA>
#> 60                  sit       <NA>       <NA>               <NA>
#> 61                            <NA>       <NA>               <NA>
#> 62                 amet       <NA>       <NA>               <NA>
#> 63                            <NA>       <NA>               <NA>
#> 64                  leo       <NA>       <NA>               <NA>
#> 65                            <NA>       <NA>               <NA>
#> 66             eleifend       <NA>       <NA>               <NA>
#> 67                   ,        <NA>       <NA>               <NA>
#> 68                  vel       <NA>       <NA>               <NA>
#> 69                            <NA>       <NA>               <NA>
#> 70            fermentum       <NA>       <NA>               <NA>
#> 71                            <NA>       <NA>               <NA>
#> 72                 nisi       <NA>       <NA>               <NA>
#> 73                            <NA>       <NA>               <NA>
#> 74               mattis       <NA>       <NA>               <NA>
#> 75                   .        <NA>       <NA>               <NA>
#> 76                 <NA>       <NA>       <NA>               <NA>
#> 77               Petals       <NA>       <NA>               <NA>
#> 78            Internode       <NA>       <NA>               <NA>
#> 79                Sepal       <NA>       <NA>               <NA>
#> 80                Bract       <NA>       <NA>               <NA>
#> 81          5,621498349       <NA>       <NA>               <NA>
#> 82          2,462106579       <NA>       <NA>               <NA>
#> 83           18,2034091       <NA>       <NA>               <NA>
#> 84          4,994616997       <NA>       <NA>               <NA>
#> 85                   AA       <NA>       <NA>               <NA>
#> 86          2,429320759       <NA>       <NA>               <NA>
#> 87          17,65204912       <NA>       <NA>               <NA>
#> 88          4,767504884       <NA>       <NA>               <NA>
#> 89                 <NA>       <NA>       <NA>               <NA>
#> 90                  AAA       <NA>       <NA>               <NA>
#> 91           25,9242382       <NA>       <NA>               <NA>
#> 92          2,066051345       <NA>       <NA>               <NA>
#> 93          18,37915478       <NA>       <NA>               <NA>
#> 94          6,489375001       <NA>       <NA>               <NA>
#> 95          25,21130805       <NA>       <NA>               <NA>
#> 96          2,901582763       <NA>       <NA>               <NA>
#> 97          17,31304737       <NA>       <NA>               <NA>
#> 98          17,07215724       <NA>       <NA>               <NA>
#> 99           18,2902189       <NA>       <NA>               <NA>
#> 100           5,7858682       <NA>       <NA>               <NA>
#> 101         25,52433147       <NA>       <NA>               <NA>
#> 102         2,655642742       <NA>       <NA>               <NA>
#> 103                <NA>       <NA>       <NA>               <NA>
#> 104         5,645575295       <NA>       <NA>               <NA>
#> 105              Merged       <NA>       <NA>               <NA>
#> 106                           <NA>       <NA>               <NA>
#> 107                cell       <NA>       <NA>               <NA>
#> 108         2,278691288       <NA>       <NA>               <NA>
#> 109                <NA>       <NA>       <NA>               <NA>
#> 110         4,828953215       <NA>       <NA>               <NA>
#> 111                <NA>       <NA>       <NA>               <NA>
#> 112         2,238467716       <NA>       <NA>               <NA>
#> 113         19,87376227       <NA>       <NA>               <NA>
#> 114         6,783500773       <NA>       <NA>               <NA>
#> 115                <NA>       <NA>       <NA>               <NA>
#> 116         2,202762147       <NA>       <NA>               <NA>
#> 117         19,85326662       <NA>       <NA>               <NA>
#> 118         5,395076839       <NA>       <NA>               <NA>
#> 119                <NA>       <NA>       <NA>               <NA>
#> 120         2,538375992       <NA>       <NA>               <NA>
#> 121         19,56545356       <NA>       <NA>               <NA>
#> 122         4,683617783       <NA>       <NA>               <NA>
#> 123          29,2459239       <NA>       <NA>               <NA>
#> 124         2,601945544       <NA>       <NA>               <NA>
#> 125         18,95335451       <NA>       <NA>               <NA>
#> 126                Note       <NA>       <NA>               <NA>
#> 127       New line note       <NA>       <NA>               <NA>
#> 128                <NA>       <NA>       <NA>               <NA>
#> 129                <NA>       <NA>       <NA>               <NA>
#>     link_to_bookmark bookmark_start character_stylename sz sz_cs
#> 1               <NA>           <NA>                <NA> NA    NA
#> 2               <NA>           <NA>                <NA> NA    NA
#> 3               <NA>          bmk_1                <NA> NA    NA
#> 4               <NA>          bmk_1                <NA> NA    NA
#> 5               <NA>          bmk_1                <NA> NA    NA
#> 6               <NA>          bmk_1                <NA> NA    NA
#> 7               <NA>          bmk_1                <NA> NA    NA
#> 8               <NA>          bmk_1                <NA> NA    NA
#> 9               <NA>          bmk_1                <NA> NA    NA
#> 10              <NA>          bmk_1                <NA> NA    NA
#> 11              <NA>          bmk_1                <NA> NA    NA
#> 12              <NA>          bmk_1                <NA> NA    NA
#> 13              <NA>          bmk_1                <NA> NA    NA
#> 14              <NA>          bmk_1                <NA> NA    NA
#> 15              <NA>          bmk_1                <NA> NA    NA
#> 16              <NA>           <NA>                <NA> NA    NA
#> 17              <NA>           <NA>                <NA> NA    NA
#> 18              <NA>           <NA>                <NA> NA    NA
#> 19              <NA>           <NA>                <NA> NA    NA
#> 20              <NA>           <NA>                <NA> NA    NA
#> 21              <NA>           <NA>                <NA> NA    NA
#> 22              <NA>           <NA>                <NA> NA    NA
#> 23              <NA>           <NA>                <NA> NA    NA
#> 24              <NA>           <NA>                <NA> NA    NA
#> 25              <NA>           <NA>                <NA> NA    NA
#> 26              <NA>           <NA>                <NA> NA    NA
#> 27              <NA>           <NA>                <NA> NA    NA
#> 28              <NA>           <NA>                <NA> NA    NA
#> 29              <NA>           <NA>                <NA> NA    NA
#> 30              <NA>           <NA>                <NA> NA    NA
#> 31              <NA>           <NA>                <NA> NA    NA
#> 32              <NA>           <NA>                <NA> NA    NA
#> 33              <NA>           <NA>                <NA> NA    NA
#> 34              <NA>           <NA>                <NA> NA    NA
#> 35              <NA>           <NA>                <NA> NA    NA
#> 36              <NA>           <NA>                <NA> NA    NA
#> 37              <NA>           <NA>                <NA> NA    NA
#> 38              <NA>           <NA>                <NA> NA    NA
#> 39              <NA>           <NA>                <NA> NA    NA
#> 40              <NA>           <NA>                <NA> NA    NA
#> 41              <NA>           <NA>                <NA> NA    NA
#> 42              <NA>           <NA>                <NA> NA    NA
#> 43              <NA>           <NA>                <NA> NA    NA
#> 44              <NA>           <NA>                <NA> NA    NA
#> 45              <NA>           <NA>                <NA> NA    NA
#> 46              <NA>           <NA>                <NA> NA    NA
#> 47              <NA>           <NA>                <NA> NA    NA
#> 48              <NA>           <NA>                <NA> NA    NA
#> 49              <NA>           <NA>                <NA> NA    NA
#> 50              <NA>           <NA>                <NA> NA    NA
#> 51              <NA>           <NA>                <NA> NA    NA
#> 52              <NA>           <NA>                <NA> NA    NA
#> 53              <NA>           <NA>                <NA> NA    NA
#> 54              <NA>           <NA>                <NA> NA    NA
#> 55              <NA>           <NA>                <NA> NA    NA
#> 56              <NA>           <NA>                <NA> NA    NA
#> 57              <NA>          bmk_2                <NA> NA    NA
#> 58              <NA>          bmk_2                <NA> NA    NA
#> 59              <NA>          bmk_2                <NA> NA    NA
#> 60              <NA>          bmk_2                <NA> NA    NA
#> 61              <NA>          bmk_2                <NA> NA    NA
#> 62              <NA>          bmk_2                <NA> NA    NA
#> 63              <NA>          bmk_2                <NA> NA    NA
#> 64              <NA>          bmk_2                <NA> NA    NA
#> 65              <NA>          bmk_2                <NA> NA    NA
#> 66              <NA>          bmk_2                <NA> NA    NA
#> 67              <NA>          bmk_2                <NA> NA    NA
#> 68              <NA>          bmk_2                <NA> NA    NA
#> 69              <NA>          bmk_2                <NA> NA    NA
#> 70              <NA>          bmk_2                <NA> NA    NA
#> 71              <NA>          bmk_2                <NA> NA    NA
#> 72              <NA>          bmk_2                <NA> NA    NA
#> 73              <NA>          bmk_2                <NA> NA    NA
#> 74              <NA>          bmk_2                <NA> NA    NA
#> 75              <NA>          bmk_2                <NA> NA    NA
#> 76              <NA>           <NA>                <NA> NA    NA
#> 77              <NA>           <NA>                <NA> NA    NA
#> 78              <NA>           <NA>                <NA> NA    NA
#> 79              <NA>           <NA>                <NA> NA    NA
#> 80              <NA>           <NA>                <NA> NA    NA
#> 81              <NA>           <NA>                <NA> NA    NA
#> 82              <NA>           <NA>                <NA> NA    NA
#> 83              <NA>           <NA>                <NA> NA    NA
#> 84              <NA>           <NA>                <NA> NA    NA
#> 85              <NA>           <NA>                <NA> NA    NA
#> 86              <NA>           <NA>                <NA> NA    NA
#> 87              <NA>           <NA>                <NA> NA    NA
#> 88              <NA>           <NA>                <NA> NA    NA
#> 89              <NA>           <NA>                <NA> NA    NA
#> 90              <NA>           <NA>                <NA> NA    NA
#> 91              <NA>           <NA>                <NA> NA    NA
#> 92              <NA>           <NA>                <NA> NA    NA
#> 93              <NA>           <NA>                <NA> NA    NA
#> 94              <NA>           <NA>                <NA> NA    NA
#> 95              <NA>           <NA>                <NA> NA    NA
#> 96              <NA>           <NA>                <NA> NA    NA
#> 97              <NA>           <NA>                <NA> NA    NA
#> 98              <NA>           <NA>                <NA> NA    NA
#> 99              <NA>           <NA>                <NA> NA    NA
#> 100             <NA>           <NA>                <NA> NA    NA
#> 101             <NA>           <NA>                <NA> NA    NA
#> 102             <NA>           <NA>                <NA> NA    NA
#> 103             <NA>           <NA>                <NA> NA    NA
#> 104             <NA>           <NA>                <NA> NA    NA
#> 105             <NA>           <NA>                <NA> NA    NA
#> 106             <NA>           <NA>                <NA> NA    NA
#> 107             <NA>           <NA>                <NA> NA    NA
#> 108             <NA>           <NA>                <NA> NA    NA
#> 109             <NA>           <NA>                <NA> NA    NA
#> 110             <NA>           <NA>                <NA> NA    NA
#> 111             <NA>           <NA>                <NA> NA    NA
#> 112             <NA>           <NA>                <NA> NA    NA
#> 113             <NA>           <NA>                <NA> NA    NA
#> 114             <NA>           <NA>                <NA> NA    NA
#> 115             <NA>           <NA>                <NA> NA    NA
#> 116             <NA>           <NA>                <NA> NA    NA
#> 117             <NA>           <NA>                <NA> NA    NA
#> 118             <NA>           <NA>                <NA> NA    NA
#> 119             <NA>           <NA>                <NA> NA    NA
#> 120             <NA>           <NA>                <NA> NA    NA
#> 121             <NA>           <NA>                <NA> NA    NA
#> 122             <NA>           <NA>                <NA> NA    NA
#> 123             <NA>           <NA>                <NA> NA    NA
#> 124             <NA>           <NA>                <NA> NA    NA
#> 125             <NA>           <NA>                <NA> NA    NA
#> 126             <NA>           <NA>                <NA> NA    NA
#> 127             <NA>           <NA>                <NA> NA    NA
#> 128             <NA>           <NA>                <NA> NA    NA
#> 129             <NA>           <NA>                <NA> NA    NA
#>     font_family_ascii font_family_eastasia font_family_hansi  font_family_cs
#> 1                <NA>                 <NA>              <NA>            <NA>
#> 2                <NA>                 <NA>              <NA>            <NA>
#> 3                <NA>                 <NA>              <NA>            <NA>
#> 4                <NA>                 <NA>              <NA>            <NA>
#> 5                <NA>                 <NA>              <NA>            <NA>
#> 6                <NA>                 <NA>              <NA>            <NA>
#> 7                <NA>                 <NA>              <NA>            <NA>
#> 8                <NA>                 <NA>              <NA>            <NA>
#> 9                <NA>                 <NA>              <NA>            <NA>
#> 10               <NA>                 <NA>              <NA>            <NA>
#> 11               <NA>                 <NA>              <NA>            <NA>
#> 12               <NA>                 <NA>              <NA>            <NA>
#> 13               <NA>                 <NA>              <NA>            <NA>
#> 14               <NA>                 <NA>              <NA>            <NA>
#> 15               <NA>                 <NA>              <NA>            <NA>
#> 16               <NA>                 <NA>              <NA>            <NA>
#> 17               <NA>                 <NA>              <NA>            <NA>
#> 18               <NA>                 <NA>              <NA>            <NA>
#> 19               <NA>                 <NA>              <NA>            <NA>
#> 20               <NA>                 <NA>              <NA>            <NA>
#> 21               <NA>                 <NA>              <NA>            <NA>
#> 22               <NA>                 <NA>              <NA>            <NA>
#> 23               <NA>                 <NA>              <NA>            <NA>
#> 24               <NA>                 <NA>              <NA>            <NA>
#> 25               <NA>                 <NA>              <NA>            <NA>
#> 26               <NA>                 <NA>              <NA>            <NA>
#> 27               <NA>                 <NA>              <NA>            <NA>
#> 28               <NA>                 <NA>              <NA>            <NA>
#> 29               <NA>                 <NA>              <NA>            <NA>
#> 30               <NA>                 <NA>              <NA>            <NA>
#> 31               <NA>                 <NA>              <NA>            <NA>
#> 32               <NA>                 <NA>              <NA>            <NA>
#> 33               <NA>                 <NA>              <NA>            <NA>
#> 34               <NA>                 <NA>              <NA>            <NA>
#> 35               <NA>                 <NA>              <NA>            <NA>
#> 36               <NA>                 <NA>              <NA>            <NA>
#> 37               <NA>                 <NA>              <NA>            <NA>
#> 38               <NA>                 <NA>              <NA>            <NA>
#> 39               <NA>                 <NA>              <NA>            <NA>
#> 40               <NA>                 <NA>              <NA>            <NA>
#> 41               <NA>                 <NA>              <NA>            <NA>
#> 42               <NA>                 <NA>              <NA>            <NA>
#> 43               <NA>                 <NA>              <NA>            <NA>
#> 44               <NA>                 <NA>              <NA>            <NA>
#> 45               <NA>                 <NA>              <NA>            <NA>
#> 46               <NA>                 <NA>              <NA>            <NA>
#> 47               <NA>                 <NA>              <NA>            <NA>
#> 48               <NA>                 <NA>              <NA>            <NA>
#> 49               <NA>                 <NA>              <NA>            <NA>
#> 50               <NA>                 <NA>              <NA>            <NA>
#> 51               <NA>                 <NA>              <NA>            <NA>
#> 52               <NA>                 <NA>              <NA>            <NA>
#> 53               <NA>                 <NA>              <NA>            <NA>
#> 54               <NA>                 <NA>              <NA>            <NA>
#> 55               <NA>                 <NA>              <NA>            <NA>
#> 56               <NA>                 <NA>              <NA>            <NA>
#> 57               <NA>                 <NA>              <NA>            <NA>
#> 58               <NA>                 <NA>              <NA>            <NA>
#> 59               <NA>                 <NA>              <NA>            <NA>
#> 60               <NA>                 <NA>              <NA>            <NA>
#> 61               <NA>                 <NA>              <NA>            <NA>
#> 62               <NA>                 <NA>              <NA>            <NA>
#> 63               <NA>                 <NA>              <NA>            <NA>
#> 64               <NA>                 <NA>              <NA>            <NA>
#> 65               <NA>                 <NA>              <NA>            <NA>
#> 66               <NA>                 <NA>              <NA>            <NA>
#> 67               <NA>                 <NA>              <NA>            <NA>
#> 68               <NA>                 <NA>              <NA>            <NA>
#> 69               <NA>                 <NA>              <NA>            <NA>
#> 70               <NA>                 <NA>              <NA>            <NA>
#> 71               <NA>                 <NA>              <NA>            <NA>
#> 72               <NA>                 <NA>              <NA>            <NA>
#> 73               <NA>                 <NA>              <NA>            <NA>
#> 74               <NA>                 <NA>              <NA>            <NA>
#> 75               <NA>                 <NA>              <NA>            <NA>
#> 76               <NA>                 <NA>              <NA>            <NA>
#> 77            Calibri      Times New Roman           Calibri Times New Roman
#> 78            Calibri      Times New Roman           Calibri Times New Roman
#> 79            Calibri      Times New Roman           Calibri Times New Roman
#> 80            Calibri      Times New Roman           Calibri Times New Roman
#> 81            Calibri      Times New Roman           Calibri Times New Roman
#> 82            Calibri      Times New Roman           Calibri Times New Roman
#> 83            Calibri      Times New Roman           Calibri Times New Roman
#> 84            Calibri      Times New Roman           Calibri Times New Roman
#> 85            Calibri      Times New Roman           Calibri Times New Roman
#> 86            Calibri      Times New Roman           Calibri Times New Roman
#> 87            Calibri      Times New Roman           Calibri Times New Roman
#> 88            Calibri      Times New Roman           Calibri Times New Roman
#> 89               <NA>                 <NA>              <NA>            <NA>
#> 90            Calibri      Times New Roman           Calibri Times New Roman
#> 91            Calibri      Times New Roman           Calibri Times New Roman
#> 92            Calibri      Times New Roman           Calibri Times New Roman
#> 93            Calibri      Times New Roman           Calibri Times New Roman
#> 94            Calibri      Times New Roman           Calibri Times New Roman
#> 95            Calibri      Times New Roman           Calibri Times New Roman
#> 96            Calibri      Times New Roman           Calibri Times New Roman
#> 97            Calibri      Times New Roman           Calibri Times New Roman
#> 98            Calibri      Times New Roman           Calibri Times New Roman
#> 99            Calibri      Times New Roman           Calibri Times New Roman
#> 100           Calibri      Times New Roman           Calibri Times New Roman
#> 101           Calibri      Times New Roman           Calibri Times New Roman
#> 102           Calibri      Times New Roman           Calibri Times New Roman
#> 103              <NA>                 <NA>              <NA>            <NA>
#> 104           Calibri      Times New Roman           Calibri Times New Roman
#> 105           Calibri      Times New Roman           Calibri Times New Roman
#> 106           Calibri      Times New Roman           Calibri Times New Roman
#> 107           Calibri      Times New Roman           Calibri Times New Roman
#> 108           Calibri      Times New Roman           Calibri Times New Roman
#> 109              <NA>                 <NA>              <NA>            <NA>
#> 110           Calibri      Times New Roman           Calibri Times New Roman
#> 111              <NA>                 <NA>              <NA>            <NA>
#> 112           Calibri      Times New Roman           Calibri Times New Roman
#> 113           Calibri      Times New Roman           Calibri Times New Roman
#> 114           Calibri      Times New Roman           Calibri Times New Roman
#> 115              <NA>                 <NA>              <NA>            <NA>
#> 116           Calibri      Times New Roman           Calibri Times New Roman
#> 117           Calibri      Times New Roman           Calibri Times New Roman
#> 118           Calibri      Times New Roman           Calibri Times New Roman
#> 119              <NA>                 <NA>              <NA>            <NA>
#> 120           Calibri      Times New Roman           Calibri Times New Roman
#> 121           Calibri      Times New Roman           Calibri Times New Roman
#> 122           Calibri      Times New Roman           Calibri Times New Roman
#> 123           Calibri      Times New Roman           Calibri Times New Roman
#> 124           Calibri      Times New Roman           Calibri Times New Roman
#> 125           Calibri      Times New Roman           Calibri Times New Roman
#> 126           Calibri      Times New Roman           Calibri Times New Roman
#> 127           Calibri      Times New Roman           Calibri Times New Roman
#> 128              <NA>                 <NA>              <NA>            <NA>
#> 129              <NA>                 <NA>              <NA>            <NA>
#>      bold italic underline   color shading shading_color shading_fill
#> 1   FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 2   FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 3   FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 4   FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 5   FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 6   FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 7   FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 8   FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 9   FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 10  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 11  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 12  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 13  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 14  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 15  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 16  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 17  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 18  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 19  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 20  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 21  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 22  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 23  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 24  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 25  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 26  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 27  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 28  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 29  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 30  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 31  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 32  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 33  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 34  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 35  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 36  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 37  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 38  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 39  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 40  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 41  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 42     NA     NA        NA    <NA>    <NA>          <NA>         <NA>
#> 43  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 44  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 45  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 46  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 47  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 48  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 49  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 50  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 51  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 52  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 53  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 54  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 55  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 56  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 57  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 58  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 59  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 60  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 61  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 62  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 63  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 64  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 65  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 66  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 67  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 68  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 69  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 70  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 71  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 72  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 73  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 74  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 75  FALSE  FALSE     FALSE    <NA>    <NA>          <NA>         <NA>
#> 76     NA     NA        NA    <NA>    <NA>          <NA>         <NA>
#> 77  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 78  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 79  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 80  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 81  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 82  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 83  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 84  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 85  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 86  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 87  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 88  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 89     NA     NA        NA    <NA>    <NA>          <NA>         <NA>
#> 90  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 91  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 92  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 93  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 94  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 95  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 96  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 97  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 98  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 99  FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 100 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 101 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 102 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 103    NA     NA        NA    <NA>    <NA>          <NA>         <NA>
#> 104 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 105 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 106 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 107 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 108 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 109    NA     NA        NA    <NA>    <NA>          <NA>         <NA>
#> 110 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 111    NA     NA        NA    <NA>    <NA>          <NA>         <NA>
#> 112 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 113 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 114 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 115    NA     NA        NA    <NA>    <NA>          <NA>         <NA>
#> 116 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 117 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 118 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 119    NA     NA        NA    <NA>    <NA>          <NA>         <NA>
#> 120 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 121 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 122 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 123 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 124 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 125 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 126 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 127 FALSE  FALSE     FALSE #000000    <NA>          <NA>         <NA>
#> 128    NA     NA        NA    <NA>    <NA>          <NA>         <NA>
#> 129    NA     NA        NA    <NA>    <NA>          <NA>         <NA>
#>     paragraph_stylename keep_with_next  align level num_id table_index row_id
#> 1             heading 1          FALSE   <NA>    NA     NA          NA     NA
#> 2             heading 1          FALSE   <NA>    NA     NA          NA     NA
#> 3                  <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 4                  <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 5                  <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 6                  <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 7                  <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 8                  <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 9                  <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 10                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 11                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 12                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 13                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 14                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 15                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 16            heading 1          FALSE   <NA>    NA     NA          NA     NA
#> 17            heading 1          FALSE   <NA>    NA     NA          NA     NA
#> 18       List Paragraph          FALSE   <NA>     1      2          NA     NA
#> 19       List Paragraph          FALSE   <NA>     1      2          NA     NA
#> 20       List Paragraph          FALSE   <NA>     1      2          NA     NA
#> 21       List Paragraph          FALSE   <NA>     1      2          NA     NA
#> 22       List Paragraph          FALSE   <NA>     1      2          NA     NA
#> 23       List Paragraph          FALSE   <NA>     1      2          NA     NA
#> 24       List Paragraph          FALSE   <NA>     1      2          NA     NA
#> 25       List Paragraph          FALSE   <NA>     1      2          NA     NA
#> 26       List Paragraph          FALSE   <NA>     1      2          NA     NA
#> 27       List Paragraph          FALSE   <NA>     1      2          NA     NA
#> 28       List Paragraph          FALSE   <NA>     1      2          NA     NA
#> 29            heading 2          FALSE   <NA>    NA     NA          NA     NA
#> 30            heading 2          FALSE   <NA>    NA     NA          NA     NA
#> 31            heading 2          FALSE   <NA>    NA     NA          NA     NA
#> 32            heading 2          FALSE   <NA>    NA     NA          NA     NA
#> 33       List Paragraph          FALSE   <NA>     1      1          NA     NA
#> 34       List Paragraph          FALSE   <NA>     1      1          NA     NA
#> 35       List Paragraph          FALSE   <NA>     1      1          NA     NA
#> 36       List Paragraph          FALSE   <NA>     1      1          NA     NA
#> 37       List Paragraph          FALSE   <NA>     1      1          NA     NA
#> 38       List Paragraph          FALSE   <NA>     1      1          NA     NA
#> 39       List Paragraph          FALSE   <NA>     1      1          NA     NA
#> 40       List Paragraph          FALSE   <NA>     1      1          NA     NA
#> 41       List Paragraph          FALSE   <NA>     1      1          NA     NA
#> 42                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 43                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 44                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 45                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 46                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 47                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 48                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 49                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 50                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 51                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 52                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 53            heading 2          FALSE   <NA>    NA     NA          NA     NA
#> 54            heading 2          FALSE   <NA>    NA     NA          NA     NA
#> 55            heading 2          FALSE   <NA>    NA     NA          NA     NA
#> 56            heading 2          FALSE   <NA>    NA     NA          NA     NA
#> 57                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 58                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 59                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 60                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 61                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 62                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 63                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 64                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 65                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 66                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 67                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 68                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 69                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 70                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 71                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 72                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 73                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 74                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 75                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 76                 <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 77                 <NA>          FALSE   <NA>    NA     NA           1      1
#> 78                 <NA>          FALSE   <NA>    NA     NA           1      1
#> 79                 <NA>          FALSE   <NA>    NA     NA           1      1
#> 80                 <NA>          FALSE   <NA>    NA     NA           1      1
#> 81                 <NA>          FALSE  right    NA     NA           1      2
#> 82                 <NA>          FALSE  right    NA     NA           1      2
#> 83                 <NA>          FALSE  right    NA     NA           1      2
#> 84                 <NA>          FALSE  right    NA     NA           1      3
#> 85                 <NA>          FALSE  right    NA     NA           1      3
#> 86                 <NA>          FALSE  right    NA     NA           1      3
#> 87                 <NA>          FALSE  right    NA     NA           1      3
#> 88                 <NA>          FALSE  right    NA     NA           1      4
#> 89                 <NA>          FALSE  right    NA     NA           1      4
#> 90                 <NA>          FALSE center    NA     NA           1      4
#> 91                 <NA>          FALSE  right    NA     NA           1      5
#> 92                 <NA>          FALSE  right    NA     NA           1      5
#> 93                 <NA>          FALSE  right    NA     NA           1      5
#> 94                 <NA>          FALSE  right    NA     NA           1      6
#> 95                 <NA>          FALSE  right    NA     NA           1      6
#> 96                 <NA>          FALSE  right    NA     NA           1      6
#> 97                 <NA>          FALSE  right    NA     NA           1      6
#> 98                 <NA>          FALSE  right    NA     NA           1      6
#> 99                 <NA>          FALSE  right    NA     NA           1      6
#> 100                <NA>          FALSE  right    NA     NA           1      7
#> 101                <NA>          FALSE  right    NA     NA           1      7
#> 102                <NA>          FALSE  right    NA     NA           1      7
#> 103                <NA>          FALSE  right    NA     NA           1      7
#> 104                <NA>          FALSE  right    NA     NA           1      8
#> 105                <NA>          FALSE  right    NA     NA           1      8
#> 106                <NA>          FALSE  right    NA     NA           1      8
#> 107                <NA>          FALSE  right    NA     NA           1      8
#> 108                <NA>          FALSE  right    NA     NA           1      8
#> 109                <NA>          FALSE  right    NA     NA           1      8
#> 110                <NA>          FALSE  right    NA     NA           1      9
#> 111                <NA>          FALSE  right    NA     NA           1      9
#> 112                <NA>          FALSE  right    NA     NA           1      9
#> 113                <NA>          FALSE  right    NA     NA           1      9
#> 114                <NA>          FALSE  right    NA     NA           1     10
#> 115                <NA>          FALSE  right    NA     NA           1     10
#> 116                <NA>          FALSE  right    NA     NA           1     10
#> 117                <NA>          FALSE  right    NA     NA           1     10
#> 118                <NA>          FALSE  right    NA     NA           1     11
#> 119                <NA>          FALSE  right    NA     NA           1     11
#> 120                <NA>          FALSE  right    NA     NA           1     11
#> 121                <NA>          FALSE  right    NA     NA           1     11
#> 122                <NA>          FALSE  right    NA     NA           1     12
#> 123                <NA>          FALSE  right    NA     NA           1     12
#> 124                <NA>          FALSE  right    NA     NA           1     12
#> 125                <NA>          FALSE  right    NA     NA           1     12
#> 126                <NA>          FALSE  right    NA     NA           1     13
#> 127                <NA>          FALSE  right    NA     NA           1     13
#> 128                <NA>          FALSE   <NA>    NA     NA          NA     NA
#> 129                <NA>          FALSE   <NA>    NA     NA          NA     NA
#>     cell_id col_span row_span is_header table_stylename
#> 1        NA       NA       NA        NA            <NA>
#> 2        NA       NA       NA        NA            <NA>
#> 3        NA       NA       NA        NA            <NA>
#> 4        NA       NA       NA        NA            <NA>
#> 5        NA       NA       NA        NA            <NA>
#> 6        NA       NA       NA        NA            <NA>
#> 7        NA       NA       NA        NA            <NA>
#> 8        NA       NA       NA        NA            <NA>
#> 9        NA       NA       NA        NA            <NA>
#> 10       NA       NA       NA        NA            <NA>
#> 11       NA       NA       NA        NA            <NA>
#> 12       NA       NA       NA        NA            <NA>
#> 13       NA       NA       NA        NA            <NA>
#> 14       NA       NA       NA        NA            <NA>
#> 15       NA       NA       NA        NA            <NA>
#> 16       NA       NA       NA        NA            <NA>
#> 17       NA       NA       NA        NA            <NA>
#> 18       NA       NA       NA        NA            <NA>
#> 19       NA       NA       NA        NA            <NA>
#> 20       NA       NA       NA        NA            <NA>
#> 21       NA       NA       NA        NA            <NA>
#> 22       NA       NA       NA        NA            <NA>
#> 23       NA       NA       NA        NA            <NA>
#> 24       NA       NA       NA        NA            <NA>
#> 25       NA       NA       NA        NA            <NA>
#> 26       NA       NA       NA        NA            <NA>
#> 27       NA       NA       NA        NA            <NA>
#> 28       NA       NA       NA        NA            <NA>
#> 29       NA       NA       NA        NA            <NA>
#> 30       NA       NA       NA        NA            <NA>
#> 31       NA       NA       NA        NA            <NA>
#> 32       NA       NA       NA        NA            <NA>
#> 33       NA       NA       NA        NA            <NA>
#> 34       NA       NA       NA        NA            <NA>
#> 35       NA       NA       NA        NA            <NA>
#> 36       NA       NA       NA        NA            <NA>
#> 37       NA       NA       NA        NA            <NA>
#> 38       NA       NA       NA        NA            <NA>
#> 39       NA       NA       NA        NA            <NA>
#> 40       NA       NA       NA        NA            <NA>
#> 41       NA       NA       NA        NA            <NA>
#> 42       NA       NA       NA        NA            <NA>
#> 43       NA       NA       NA        NA            <NA>
#> 44       NA       NA       NA        NA            <NA>
#> 45       NA       NA       NA        NA            <NA>
#> 46       NA       NA       NA        NA            <NA>
#> 47       NA       NA       NA        NA            <NA>
#> 48       NA       NA       NA        NA            <NA>
#> 49       NA       NA       NA        NA            <NA>
#> 50       NA       NA       NA        NA            <NA>
#> 51       NA       NA       NA        NA            <NA>
#> 52       NA       NA       NA        NA            <NA>
#> 53       NA       NA       NA        NA            <NA>
#> 54       NA       NA       NA        NA            <NA>
#> 55       NA       NA       NA        NA            <NA>
#> 56       NA       NA       NA        NA            <NA>
#> 57       NA       NA       NA        NA            <NA>
#> 58       NA       NA       NA        NA            <NA>
#> 59       NA       NA       NA        NA            <NA>
#> 60       NA       NA       NA        NA            <NA>
#> 61       NA       NA       NA        NA            <NA>
#> 62       NA       NA       NA        NA            <NA>
#> 63       NA       NA       NA        NA            <NA>
#> 64       NA       NA       NA        NA            <NA>
#> 65       NA       NA       NA        NA            <NA>
#> 66       NA       NA       NA        NA            <NA>
#> 67       NA       NA       NA        NA            <NA>
#> 68       NA       NA       NA        NA            <NA>
#> 69       NA       NA       NA        NA            <NA>
#> 70       NA       NA       NA        NA            <NA>
#> 71       NA       NA       NA        NA            <NA>
#> 72       NA       NA       NA        NA            <NA>
#> 73       NA       NA       NA        NA            <NA>
#> 74       NA       NA       NA        NA            <NA>
#> 75       NA       NA       NA        NA            <NA>
#> 76       NA       NA       NA        NA            <NA>
#> 77        1        1        1      TRUE   Light Shading
#> 78        2        1        1      TRUE   Light Shading
#> 79        3        1        1      TRUE   Light Shading
#> 80        4        1        1      TRUE   Light Shading
#> 81        1        2        1     FALSE   Light Shading
#> 82        3        2        1     FALSE   Light Shading
#> 83        4        2        1     FALSE   Light Shading
#> 84        1        1        1     FALSE   Light Shading
#> 85        2        1        2     FALSE   Light Shading
#> 86        3        1        1     FALSE   Light Shading
#> 87        4        1        1     FALSE   Light Shading
#> 88        1        1        1     FALSE   Light Shading
#> 89        2        1        0     FALSE   Light Shading
#> 90        3        2        1     FALSE   Light Shading
#> 91        1        2        1     FALSE   Light Shading
#> 92        3        1        1     FALSE   Light Shading
#> 93        4        1        1     FALSE   Light Shading
#> 94        1        1        1     FALSE   Light Shading
#> 95        2        1        1     FALSE   Light Shading
#> 96        3        1        1     FALSE   Light Shading
#> 97        4        1        1     FALSE   Light Shading
#> 98        4        1        1     FALSE   Light Shading
#> 99        4        1        3     FALSE   Light Shading
#> 100       1        1        1     FALSE   Light Shading
#> 101       2        1        1     FALSE   Light Shading
#> 102       3        1        1     FALSE   Light Shading
#> 103       4        1        0     FALSE   Light Shading
#> 104       1        1        1     FALSE   Light Shading
#> 105       2        1        4     FALSE   Light Shading
#> 106       2        1        4     FALSE   Light Shading
#> 107       2        1        4     FALSE   Light Shading
#> 108       3        1        1     FALSE   Light Shading
#> 109       4        1        0     FALSE   Light Shading
#> 110       1        1        1     FALSE   Light Shading
#> 111       2        1        0     FALSE   Light Shading
#> 112       3        1        1     FALSE   Light Shading
#> 113       4        1        1     FALSE   Light Shading
#> 114       1        1        1     FALSE   Light Shading
#> 115       2        1        0     FALSE   Light Shading
#> 116       3        1        1     FALSE   Light Shading
#> 117       4        1        1     FALSE   Light Shading
#> 118       1        1        1     FALSE   Light Shading
#> 119       2        1        0     FALSE   Light Shading
#> 120       3        1        1     FALSE   Light Shading
#> 121       4        1        1     FALSE   Light Shading
#> 122       1        1        1     FALSE   Light Shading
#> 123       2        1        1     FALSE   Light Shading
#> 124       3        1        1     FALSE   Light Shading
#> 125       4        1        1     FALSE   Light Shading
#> 126       1        4        1     FALSE   Light Shading
#> 127       4        4        1     FALSE   Light Shading
#> 128      NA       NA       NA        NA            <NA>
#> 129      NA       NA       NA        NA            <NA>
```

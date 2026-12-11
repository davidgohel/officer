# generates unique identifiers

generates unique identifiers based on
[`uuid::UUIDgenerate()`](https://rdrr.io/pkg/uuid/man/UUIDgenerate.html).

## Usage

``` r
uuid_generate(n = 1, ...)
```

## Arguments

- n:

  integer, number of unique identifiers to generate.

- ...:

  arguments sent to
  [`uuid::UUIDgenerate()`](https://rdrr.io/pkg/uuid/man/UUIDgenerate.html)

## Examples

``` r
uuid_generate(n = 5)
#> [1] "79cabe0f-36dd-48a2-b168-a7d847425cae"
#> [2] "af562010-50a0-43b1-96fa-8213afa04eb1"
#> [3] "1f9e1d3e-0fb9-4a28-b039-23672dcc3ee2"
#> [4] "3887036f-fb87-40f8-809b-55f06d7ca569"
#> [5] "6f640b0e-d7a3-4bbb-aa4b-53aa1728ea47"
```

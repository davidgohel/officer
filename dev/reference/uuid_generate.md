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
#> [1] "684daeaa-24f2-4c03-94b2-6d6f589e67e5"
#> [2] "edc8d15e-22c5-44be-95ba-2ab609190844"
#> [3] "5cb1ecb8-6354-41d3-af1b-176d9c995a78"
#> [4] "2cb4a285-bf50-42de-8dbf-00af621b1044"
#> [5] "20ebeaae-bf25-4676-acf5-945b0828d3c0"
```

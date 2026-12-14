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
#> [1] "0b5f8697-a76a-48b9-b802-85a76cbdc8d6"
#> [2] "2abde14d-ecea-417d-a99a-c8576c3b4211"
#> [3] "b6501dd0-60d8-4cc0-a912-3ae2d22818ed"
#> [4] "8145de90-c35e-4ad9-b0e3-6840ab9e8845"
#> [5] "ed6cdf89-d675-4d20-9063-74b9833747ef"
```

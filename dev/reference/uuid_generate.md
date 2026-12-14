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
#> [1] "0dabcad1-464a-4fdb-87dd-b4fa50cfb006"
#> [2] "79e75cba-ce3a-49fc-86ca-21ee061a5705"
#> [3] "73f695eb-5467-4049-8424-368d5277de19"
#> [4] "0b2c9b3a-632c-44ca-bbf0-01833bdc44cc"
#> [5] "37763419-5561-43e5-a405-5082edf5eccb"
```

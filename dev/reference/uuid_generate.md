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
#> [1] "ed592162-65eb-4b26-9f86-db5ecc3b2c1c"
#> [2] "60494f12-a8e4-42dd-abdd-378194babe6d"
#> [3] "6b7543e9-c039-4786-9adb-18d485ec34b9"
#> [4] "adc36268-706b-48d4-8292-f0102aa1395c"
#> [5] "96829134-e4fa-4df4-b954-73d223abcb46"
```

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
#> [1] "506242ed-4491-451c-832e-54260430b84d"
#> [2] "21a15536-01b5-44e8-8c76-23f3e0906a98"
#> [3] "a979c87d-5e8c-411e-a7e6-f01cc6ee901a"
#> [4] "4fbbc4b9-a3a7-43d7-87aa-4c7ee737cca3"
#> [5] "0d06231d-5660-421b-87f6-a512972d4376"
```

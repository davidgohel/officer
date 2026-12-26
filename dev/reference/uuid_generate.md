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
#> [1] "534715ef-603f-4d97-a2ca-16a4caf3c214"
#> [2] "290c6137-cc0f-4795-80b3-53396ce5e3d0"
#> [3] "7ebbcae1-ff32-4566-8872-8665eec59937"
#> [4] "29c19e7b-c0b0-4412-ab2e-3c5e3ceeb8a6"
#> [5] "4b4d04c3-dcc8-40a9-914f-6433f9a1e180"
```

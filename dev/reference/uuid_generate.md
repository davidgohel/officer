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
#> [1] "26d2f510-05fe-4800-a6d4-6f4cadf66e18"
#> [2] "f027c01e-e97f-47c0-bdf4-5dd1360043e9"
#> [3] "518d00e2-f2f1-4723-a4ff-ba84a312aded"
#> [4] "c91ee818-e50c-482b-91bb-61c0330fad16"
#> [5] "fe876725-2b51-4843-a33a-d2ce5a65eff0"
```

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
#> [1] "a3d2f881-6a12-4af5-ac68-08ed933d6cbe"
#> [2] "f8ddc2b4-8fd6-42ce-aaf2-1d5747c114e1"
#> [3] "a89544e4-5c5c-40e5-99e9-29d830abc7ee"
#> [4] "86cfbd7f-a0fa-4cba-b321-346675cb9540"
#> [5] "3e43594f-223c-4f5e-a73d-17c1ae390d84"
```

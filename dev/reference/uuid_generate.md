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
#> [1] "cfca9f9a-ebb4-4ee3-a05c-f4766367225e"
#> [2] "2bcbf9a7-ed46-451d-bcf3-5c99b5bae018"
#> [3] "cfbe4df4-07a8-4c54-8e60-9acb67b55568"
#> [4] "f4d1c3ea-2a44-4ee0-92cf-c1cbe1a4ab72"
#> [5] "79d7a458-0d29-494d-8328-2a9bb51f5f33"
```

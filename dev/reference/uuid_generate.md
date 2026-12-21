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
#> [1] "833d3829-612e-4004-8644-188526aa9c9b"
#> [2] "9ab03284-6901-47f7-a948-2bb3514c8d91"
#> [3] "5a0299aa-91af-4e66-861e-f7fa6c996136"
#> [4] "9e18d0de-261b-4860-a8e6-7570c50e0b67"
#> [5] "1212ff62-5ea1-46a7-92f3-0698223081fa"
```

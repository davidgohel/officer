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
#> [1] "ad3d475c-5ca6-4165-aa0d-54cbaa2d7242"
#> [2] "d8a669f6-b4cb-494a-b824-8dc2390fefda"
#> [3] "d9c8d426-3754-4df8-87a3-d82a96513e56"
#> [4] "c37f9cdd-cdb4-40c8-a640-3f255c998cf4"
#> [5] "751110a7-3794-4ad4-b48f-462df734d140"
```

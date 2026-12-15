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
#> [1] "fef7a4fa-9f8c-45ac-8fac-790c45ba5d3e"
#> [2] "36cddb5d-def6-4c13-9aa9-7f10f8565aeb"
#> [3] "1f1f062a-5000-4a89-8fe4-594a929e0e2b"
#> [4] "5ea365c7-64fd-416b-8695-bf7908b1e09a"
#> [5] "eea8fea3-8b3a-4a8c-b39e-cd3d895d5b52"
```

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
#> [1] "5f68f856-3606-4677-96fa-3849166b656a"
#> [2] "29c2042d-621d-4876-a74b-7d8b6331794a"
#> [3] "c34a3550-53cb-4d7a-910e-21d805b0e174"
#> [4] "e07a197c-3e0d-4ba5-b71d-ea6940da8b52"
#> [5] "2ee00cad-0ad2-4a7b-a3db-ee6d1a775f9f"
```

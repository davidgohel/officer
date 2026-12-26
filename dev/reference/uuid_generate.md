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
#> [1] "8ca682f5-70b8-4ea4-81b3-bab11badaf8b"
#> [2] "36099318-2937-42d7-b385-cc2e444a30c9"
#> [3] "8d5a9b8d-b510-4ccb-b7ee-dcbab947f29f"
#> [4] "7bd71188-88e8-4553-be05-9084e19e7e4e"
#> [5] "99652bff-8bb1-47cc-a50e-dcd67ec65d49"
```

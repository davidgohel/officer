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
#> [1] "98dcb3f1-a401-462a-b759-02d8724eff16"
#> [2] "f81d0b82-d31d-4cf8-a8b5-664ae8570aff"
#> [3] "fb8046bb-92e8-4c97-9c15-c2167914f566"
#> [4] "d32ad100-e343-49a5-97c5-916441a60592"
#> [5] "aeaa1bf7-9868-4a94-b81e-989f3250f596"
```

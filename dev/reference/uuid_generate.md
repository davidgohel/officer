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
#> [1] "7f28a986-1adb-4003-b095-c730af0a93ee"
#> [2] "7785a498-ace1-4b00-96d7-af8055cc0cc2"
#> [3] "76daa5ef-ea0e-46ed-906c-ca2de1bd9c6f"
#> [4] "fd6b5f13-7363-4ee2-9916-f01c330521a0"
#> [5] "a95130c6-fa40-4209-82e2-0ee6c3d6d2ef"
```

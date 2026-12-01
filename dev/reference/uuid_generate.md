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
#> [1] "8c6de8ea-7318-46e9-9a54-60716dd87d24"
#> [2] "9bd37b1b-143a-4c09-8854-a6724dfdbe8d"
#> [3] "c908edde-0e6c-46e9-8458-4b692d2e58b4"
#> [4] "7d58cf6a-7691-48a5-8f78-37f9250c34b1"
#> [5] "3f584b25-9d93-467b-ac9b-1246802b97a5"
```

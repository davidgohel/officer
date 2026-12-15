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
#> [1] "ae4be3a7-cdb1-4363-8a85-598c8ace7e79"
#> [2] "34203789-1e68-495c-863c-93e7308131d0"
#> [3] "024025c1-7ce5-4866-8623-0df30987582e"
#> [4] "4e9a7c5d-c8c6-4a8f-b6ab-90007bc6feab"
#> [5] "e05e37d5-d034-420e-a046-cdc684709310"
```

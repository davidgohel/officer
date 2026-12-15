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
#> [1] "037663ce-58fa-4562-9ab1-4d95c0f0588d"
#> [2] "edbc90bf-4c1d-47b4-9189-609e75c518a6"
#> [3] "f2767f11-b93b-4059-8a60-5dbdd8042faa"
#> [4] "c5415e5b-923c-4fd7-9720-a4814e81f151"
#> [5] "853e002b-5574-42c7-a339-e4c29626f238"
```

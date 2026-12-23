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
#> [1] "944c75bd-7cd6-4bc9-af5a-9f825eebd2ec"
#> [2] "5864e3ba-b6fb-4a30-b6a8-d6bc3aed94db"
#> [3] "58af8da4-3345-403d-a0ea-daf268b58b0e"
#> [4] "c99b61cb-d4e4-413d-b356-511463a41ac7"
#> [5] "137019e9-5f84-468c-b649-b0e07b8b72ad"
```

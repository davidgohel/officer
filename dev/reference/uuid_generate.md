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
#> [1] "68f5d960-c379-4467-9787-db4043172238"
#> [2] "6c66a3fb-3031-4dd0-9905-24781b5c435c"
#> [3] "9ff59cca-9713-4d13-bf40-8036c8130537"
#> [4] "cf4d9411-82a5-4c7e-81f5-d2b93c8c01a0"
#> [5] "f8d74e88-9eb8-49f0-8764-374e865fb557"
```

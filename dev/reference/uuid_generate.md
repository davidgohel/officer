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
#> [1] "b307bdf6-df23-4499-92c1-20622c618f4c"
#> [2] "d0a7dd35-686c-497b-bc58-6a89528ef825"
#> [3] "b554b069-4608-4328-9e32-3e247a2393b7"
#> [4] "0de702cd-035d-4443-b6ce-2d87af6df258"
#> [5] "b6e65fcd-a444-4f32-a09a-16a33ae7fba5"
```

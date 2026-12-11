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
#> [1] "bd35bf04-698c-487e-bfeb-d0f92c925600"
#> [2] "2a0c69b1-4ee9-4e87-864e-9b91cb5f7d28"
#> [3] "b56e235a-f1e7-42ee-8ba9-017d2e6c4b33"
#> [4] "cc03b8f9-a215-4e5e-839f-5af44e6e8700"
#> [5] "2a13abea-23a9-45d8-b061-f7b56b5d2553"
```

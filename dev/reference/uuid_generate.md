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
#> [1] "ec7b7586-7e24-488d-a9b8-169a173329fd"
#> [2] "5fc982ed-433a-468f-8a56-6251d3c60451"
#> [3] "a9536b7b-7395-4970-8f09-0c4636f54935"
#> [4] "4e56ee86-46d8-4616-a711-10dc45c158d7"
#> [5] "1a6be5c6-f151-47d8-86e0-af4a745a40d5"
```

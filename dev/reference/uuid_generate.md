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
#> [1] "c4942167-d3a3-4cd5-8bb6-44b252cc94c1"
#> [2] "491091ec-9d25-4ca6-b714-7d9c2c7883da"
#> [3] "8e4adfed-0104-463e-99bb-e838efb8c913"
#> [4] "8003cfa1-d6dc-4890-a4ba-27022454efc8"
#> [5] "5c4d2c74-3f6b-4c95-9ffc-a629f8499321"
```

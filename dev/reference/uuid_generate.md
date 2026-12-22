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
#> [1] "530fe439-415d-4949-90b7-4712e8bf9f48"
#> [2] "db83625f-151f-454c-8eae-a5f31bef02e3"
#> [3] "c6ffcb03-3274-4c24-a693-ea851cc49a24"
#> [4] "171f563b-e797-4fa0-a765-7015c036af0c"
#> [5] "4b2340b1-24bb-44b3-8e36-f0204e12c491"
```

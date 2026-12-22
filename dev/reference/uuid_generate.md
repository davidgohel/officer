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
#> [1] "347b403e-2d8d-4129-b6b4-97396aabda79"
#> [2] "35ee18f2-0a29-40d9-b25e-f2ff583c9d06"
#> [3] "f5b69e01-ecbe-459b-bdef-4bf742e1bda5"
#> [4] "5831dbe5-5a9f-44d0-955a-5c87a267dc6e"
#> [5] "f35c76c4-8650-4694-80d0-49ac35f2102d"
```

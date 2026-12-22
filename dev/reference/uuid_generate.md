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
#> [1] "64086e2a-2b14-44f4-b2de-5067df8a7275"
#> [2] "07218865-4e42-4ac8-9e6b-dfc7be590deb"
#> [3] "d574e7b7-a7a7-4d38-90e2-7314d94366b7"
#> [4] "1eb6619c-c367-407a-9bf6-d99c6a67edc1"
#> [5] "52e34cc2-ba00-461c-bf4e-19d1fde7827a"
```

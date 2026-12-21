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
#> [1] "505dfee1-9d98-4424-a206-6551e01d526a"
#> [2] "dedc08ae-d3c4-4287-9f9c-fe657401f0e6"
#> [3] "f73eca4a-573b-4077-a5d3-87b6f2568a3d"
#> [4] "74a16d16-89e8-41ee-ac2f-0c25dcdff58a"
#> [5] "1b9ed5ee-e0f4-424a-b275-cb0ca573f3bf"
```

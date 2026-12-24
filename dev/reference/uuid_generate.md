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
#> [1] "3e9e3912-eeff-4b28-b757-78f46204da78"
#> [2] "317b786e-198a-4629-ad9f-4cf21fc320d7"
#> [3] "fb874c72-a7b4-4e69-a5eb-fde633dd3b2f"
#> [4] "249b2f42-1517-473c-92da-72d091e44f9b"
#> [5] "af44e2d5-ff33-4894-be01-5a0bbc9a8d7a"
```

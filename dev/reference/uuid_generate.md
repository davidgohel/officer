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
#> [1] "eb5ac43a-c44c-46a9-b17f-6b16f25ef12b"
#> [2] "f20eda44-619d-43ce-9ffa-a91398a57956"
#> [3] "96dde788-6ed2-41a1-8be8-8c61fe2d1280"
#> [4] "74418428-9929-4162-9676-234284c61714"
#> [5] "ebbc5387-e728-4ee5-92a5-86e8a30c75f6"
```

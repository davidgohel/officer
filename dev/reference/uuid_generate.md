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
#> [1] "d581a71b-118c-428d-85fe-d533f2bc0db6"
#> [2] "d64c701d-4251-43ed-b7cd-5cafe8f2fb44"
#> [3] "f28c0776-33ad-4870-ac85-7c77f47603c4"
#> [4] "ef1ea026-5d83-4242-90c1-ca69bbcbab78"
#> [5] "4db8cb84-d015-4cc6-9e35-82fc55fabb38"
```

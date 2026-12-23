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
#> [1] "890871a8-937b-425b-b50f-48f302d0a27b"
#> [2] "f501263c-66ca-409c-86d5-7cecc71c67cb"
#> [3] "266b8f92-bb6a-4fc4-8427-6de829715991"
#> [4] "62461898-7a73-4a5f-85a6-f5fc5e199425"
#> [5] "3df1c75b-92dd-4ced-ae3e-b1ee1a225283"
```

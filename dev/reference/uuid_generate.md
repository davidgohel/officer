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
#> [1] "f7626c1c-5109-49ce-bc2f-da3f6a0ceda4"
#> [2] "475ef860-c9d6-44da-b31c-41b9bb776183"
#> [3] "3a91ddb7-5f0f-4fd8-b87d-f001410ae6a9"
#> [4] "dae1041b-0a51-4f74-9382-a38f3e09db7b"
#> [5] "2e6dd16c-5449-4483-876c-56cca176b801"
```

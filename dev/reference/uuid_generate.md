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
#> [1] "ad05811b-b8da-4229-bd87-2a0cbacfdc57"
#> [2] "1225adfd-f692-4543-b21b-e8be197ed1a0"
#> [3] "23b8b3fe-100c-4d31-a4f5-e406a6fc9e03"
#> [4] "b6c3b465-a948-47c1-a462-1deffa0da110"
#> [5] "9a422cc2-4583-4238-9f43-94ac62639dca"
```

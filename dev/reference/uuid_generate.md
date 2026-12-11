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
#> [1] "ee250cee-d533-414b-b2e3-8dad25ec2586"
#> [2] "5c5fdd38-3f9c-490b-a764-bab541c72d9e"
#> [3] "94b07844-8bc8-456b-b4ef-bebdbb553f9d"
#> [4] "06979e58-ffde-4224-b4d6-fb5f008743ec"
#> [5] "7b7ce2f8-9f44-4f63-b4de-b8cadb175d01"
```

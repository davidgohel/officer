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
#> [1] "7f798b68-f088-404b-8699-40b627312188"
#> [2] "e6467767-b414-4f75-bc30-733bb35ac8e9"
#> [3] "5457b297-f1c0-44ab-89d1-9ff8e677297e"
#> [4] "e119068f-7619-49be-ae33-fdd8a3fa7ed4"
#> [5] "67b05115-273c-44e3-a5b9-1a8b903bed10"
```

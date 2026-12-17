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
#> [1] "ca04a118-cfb1-41b7-8174-ce19edc39e7d"
#> [2] "e7220746-5dca-4d26-b9d5-9369ba98885a"
#> [3] "6ab51967-6dca-4892-864c-5d0d06ce6d4d"
#> [4] "b4c4b32f-a34d-4fd1-8121-5b4b776cca24"
#> [5] "ebbebc6d-78dd-46d4-897b-58a934280b91"
```

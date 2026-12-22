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
#> [1] "289cac66-a658-4674-8e86-764fcb6ed7e4"
#> [2] "94063725-d000-452d-85a1-266f17725faa"
#> [3] "08c53c7e-15ce-4405-9296-669cc43e033f"
#> [4] "0602774e-fa0f-4373-89f0-b94230bac004"
#> [5] "a7d40d3c-2c60-4162-9b13-ab2c419851c8"
```

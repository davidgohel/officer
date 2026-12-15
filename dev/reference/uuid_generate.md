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
#> [1] "42be5e0c-e092-4792-b53e-7613375c7c7f"
#> [2] "8ddf3b5b-9f29-4262-9acf-5a166eb9fcb1"
#> [3] "01fc7077-6747-4555-8c89-dd8c69746c6c"
#> [4] "96575a44-bddf-402e-926d-bd3ec79879f7"
#> [5] "1fcc84dd-d22f-4fc8-bc1a-c519cdb3c0d0"
```

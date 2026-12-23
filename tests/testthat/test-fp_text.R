
test_that("rpr_pml writes the fonts in the order of the schema", {
  x <- rpr_pml(fp_text(font.family = "Arial", eastasia.family = "MS Mincho", cs.family = "Arial", hansi.family = "Arial"))
  expect_match(x, "<a:latin [^>]*/><a:ea [^>]*/><a:cs [^>]*/><a:sym ")
})

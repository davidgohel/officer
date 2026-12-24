
test_that("rpr_pml writes the fonts in the order of the schema", {
  x <- rpr_pml(fp_text(font.family = "Arial", eastasia.family = "MS Mincho", cs.family = "Arial", hansi.family = "Arial"))
  expect_match(x, "<a:latin [^>]*/><a:ea [^>]*/><a:cs [^>]*/></a:rPr>")
  expect_no_match(x, "a:sym", fixed = TRUE)
})

test_that("rpr_pml writes the properties of a text without a colour", {
  x <- rpr_pml(fp_text_lite(font.size = 18, bold = TRUE))
  expect_match(x, 'sz="1800"', fixed = TRUE)
  expect_match(x, 'b="1"', fixed = TRUE)
  expect_no_match(x, "solidFill", fixed = TRUE)
  expect_no_match(x, "strike=", fixed = TRUE)
})

test_that("rpr_pml writes a text shading without a text colour", {
  x <- rpr_pml(fp_text_lite(shading.color = "#FFCC99"))
  expect_match(x, '<a:highlight><a:srgbClr val="FFCC99">', fixed = TRUE)
})

test_that("rpr_pml writes a transparent text with its other properties", {
  x <- rpr_pml(fp_text(color = "transparent", bold = TRUE))
  expect_match(x, 'b="1"', fixed = TRUE)
  expect_match(x, '<a:alpha val="0"/>', fixed = TRUE)
})

test_that("rpr_pml writes nothing for a text that sets nothing", {
  expect_identical(rpr_pml(fp_text_lite()), "")
})

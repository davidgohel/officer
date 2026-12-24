test_that("fp_cell_lite() sets only what it is given", {
  x <- fp_cell_lite(background.color = "yellow")
  expect_s3_class(x, "fp_cell")
  expect_equal(x$background.color, "yellow")
  expect_null(x$border.top)
  expect_true(is.na(x$vertical.align))
  expect_true(is.na(x$margin.left))
  expect_true(is.na(x$text.direction))
})

test_that("fp_cell_lite() spreads its shortcuts", {
  b <- fp_border(width = 2)
  x <- fp_cell_lite(border = b, border.top = fp_border(width = 3), margin = 4, margin.left = 1)
  expect_equal(x$border.bottom$width, 2)
  expect_equal(x$border.top$width, 3)
  expect_equal(c(x$margin.right, x$margin.left), c(4L, 1L))
})

test_that("fp_cell_lite() refuses a wrong value", {
  expect_error(fp_cell_lite(vertical.align = "middle"))
  expect_error(fp_cell_lite(margin = -1))
  expect_error(fp_cell_lite(border.top = "red"))
})

test_that("a lite cell writes only what it is given", {
  x <- fp_cell_lite(background.color = "yellow")
  wml <- format(x, type = "wml")
  expect_match(wml, "w:fill=\"FFFF00\"", fixed = TRUE)
  expect_no_match(wml, "tcBorders|tcMar|vAlign")
  pml <- format(x, type = "pml")
  expect_equal(pml, "<a:tcPr><a:solidFill><a:srgbClr val=\"FFFF00\"><a:alpha val=\"100000\"/></a:srgbClr></a:solidFill></a:tcPr>")
  expect_no_match(format(x, type = "html"), "vertical-align|margin|border")
  expect_no_match(format(x, type = "rtf"), "NA|clvertal")
})

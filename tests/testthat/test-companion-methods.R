test_that("ph_with() names the package to load for a companion object", {
  skip_if("mschart" %in% loadedNamespaces())
  x <- add_slide(read_pptx(), "Title and Content")
  chart <- structure(list(), class = "ms_chart")
  expect_error(
    ph_with(x, chart, location = ph_location_type("body")),
    "library\\(mschart\\)"
  )
})

test_that("ph_with() says it cannot place an unknown object", {
  x <- add_slide(read_pptx(), "Title and Content")
  expect_error(
    ph_with(x, list(1), location = ph_location_type("body")),
    "cannot place an object of class <list>"
  )
})

test_that("the default does not hide the method of a loaded package", {
  # a companion package registers its method when it is loaded, as here
  registerS3method(
    "ph_with",
    "officer_test_companion",
    function(x, value, location, ...) "placed by the companion",
    envir = globalenv()
  )
  x <- add_slide(read_pptx(), "Title and Content")
  value <- structure(list(), class = c("officer_test_companion", "flextable"))
  expect_equal(
    ph_with(x, value, location = ph_location_type("body")),
    "placed by the companion"
  )
})

test_that("body_add() names the function of a companion package", {
  doc <- read_docx()
  expect_error(
    body_add(doc, structure(list(), class = "flextable")),
    "flextable::body_add_flextable"
  )
  expect_error(
    body_add(doc, structure(list(), class = "ms_chart")),
    "mschart::body_add_chart"
  )
  expect_error(
    body_add(doc, structure(list(), class = "dml")),
    "rvg::body_add_vg"
  )
})

test_that("body_add() says it cannot add an unknown object", {
  expect_error(
    body_add(read_docx(), list(1)),
    "cannot add an object of class <list>"
  )
})

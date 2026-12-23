test_that("what a workbook cannot hold is said with the class officer_left_out", {
  x <- read_xlsx()
  expect_warning(
    sheet_write_data(x, data.frame(v = c(1, Inf)), sheet = "Feuil1"),
    class = "officer_left_out"
  )
  expect_warning(
    sheet_write_data(x, "con\x01trole", sheet = "Feuil1"),
    class = "officer_left_out"
  )
  expect_warning(
    sheet_write_data(
      x,
      fpar(ftext("p. "), run_word_field("PAGE")),
      sheet = "Feuil1"
    ),
    "Silence with",
    class = "officer_left_out"
  )
})

test_that("options(officer.left_out_warnings = FALSE) silences them, and only them", {
  withr::local_options(officer.left_out_warnings = FALSE)
  x <- read_xlsx()
  expect_no_warning(
    sheet_write_data(x, data.frame(v = c(1, Inf)), sheet = "Feuil1")
  )
  expect_no_warning(
    sheet_write_data(
      x,
      fpar(ftext("p. "), run_word_field("PAGE")),
      sheet = "Feuil1"
    )
  )
})

test_that("the transparency of a colour is said where the format has none", {
  half <- fpar(
    ftext("x", fp_text_lite(color = "#00000080")),
    ftext("y", fp_text_lite(color = "black", shading.color = "#FFCC9980"))
  )
  said <- function(expr) {
    m <- character(0)
    withCallingHandlers(expr, officer_left_out_style = function(c) {
      m <<- c(m, conditionMessage(c))
      invokeRestart("muffleWarning")
    })
    m
  }
  expect_match(said(body_add_fpar(read_docx(), half)), "a Word document: transparency (2 colours", fixed = TRUE)
  expect_match(said(body_add(read_docx(), block_list(half))), "transparency", fixed = TRUE)
  expect_match(said(rtf_add(rtf_doc(), half)), "an RTF document: transparency", fixed = TRUE)
  wb <- add_sheet(read_xlsx(), label = "a")
  xl <- said(sheet_write_data(wb, half, sheet = "a"))
  expect_true(any(grepl("a workbook: transparency", xl, fixed = TRUE)))
  # an opaque colour, a fully transparent one, and a slide say nothing
  expect_length(said(body_add_fpar(read_docx(), fpar(ftext("x", fp_text_lite(color = "red"))))), 0)
  expect_length(said(body_add_fpar(read_docx(), fpar(ftext("x", fp_text_lite(color = "#FF000000"))))), 0)
  pptx <- add_slide(read_pptx(), layout = "Title and Content", master = "Office Theme")
  expect_length(said(ph_with(pptx, half, location = ph_location_type())), 0)
})

test_that("the background of a text in a cell is left out and said", {
  wb <- add_sheet(read_xlsx(), label = "a")
  p <- fpar(ftext("x", fp_text_lite(color = "black", shading.color = "yellow")))
  m <- character(0)
  withCallingHandlers(
    sheet_write_data(wb, p, sheet = "a"),
    officer_left_out_style = function(c) {
      m <<- c(m, conditionMessage(c))
      invokeRestart("muffleWarning")
    }
  )
  expect_length(m, 1)
  expect_match(m, "a workbook: text background (1)", fixed = TRUE)
})

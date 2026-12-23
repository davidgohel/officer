sheet_xml <- function(x) {
  f <- tempfile(fileext = ".xlsx")
  print(x, target = f)
  d <- tempfile()
  utils::unzip(f, exdir = d)
  sheets <- list.files(file.path(d, "xl", "worksheets"), "xml$", full.names = TRUE)
  paste(readLines(sheets[1], warn = FALSE), collapse = "\n")
}

paragraphs <- list(
  fpar(ftext("a", fp_text_lite(bold = TRUE)), " b"),
  fpar("c", fp_p = fp_par(text.align = "right")),
  fpar("d\ne"),
  fpar(ftext("x", fp_text_lite(vertical.align = "superscript")))
)
rows <- c(1, 1, 2, 3)
cols <- c(1, 2, 1, 2)

test_that("cells written in one call are the cells written one by one", {
  for (fp_c in list(NULL, fp_cell(border = fp_border(color = "red")))) {
    one_by_one <- read_xlsx()
    sheet <- sheet_names(one_by_one)[1]
    for (i in seq_along(paragraphs)) {
      one_by_one <- sheet_write_data(one_by_one, paragraphs[[i]], sheet = sheet,
        start_row = rows[i], start_col = cols[i], fp_c = fp_c)
    }
    at_once <- sheet_write_cells(read_xlsx(), paragraphs, sheet = sheet,
      rows = rows, cols = cols, fp_c = fp_c)
    expect_identical(sheet_xml(at_once), sheet_xml(one_by_one))
  }
})

test_that("a list of cell formats gives each cell its own", {
  red <- fp_cell(background.color = "#FF0000")
  blue <- fp_cell(background.color = "#0000FF")
  x <- read_xlsx()
  sheet <- sheet_names(x)[1]
  at_once <- sheet_write_cells(x, paragraphs[1:2], sheet = sheet,
    rows = c(1, 1), cols = c(1, 2), fp_c = list(red, blue))
  one_by_one <- sheet_write_data(read_xlsx(), paragraphs[[1]], sheet = sheet, fp_c = red)
  one_by_one <- sheet_write_data(one_by_one, paragraphs[[2]], sheet = sheet, start_col = 2, fp_c = blue)
  expect_identical(sheet_xml(at_once), sheet_xml(one_by_one))
})

test_that("a block_list is taken as a list of paragraphs", {
  x <- read_xlsx()
  sheet <- sheet_names(x)[1]
  expect_identical(
    sheet_xml(sheet_write_cells(x, do.call(block_list, paragraphs), sheet = sheet, rows = rows, cols = cols)),
    sheet_xml(sheet_write_cells(read_xlsx(), paragraphs, sheet = sheet, rows = rows, cols = cols))
  )
})

test_that("what a cell cannot hold is said once for the call", {
  x <- read_xlsx()
  sheet <- sheet_names(x)[1]
  img <- file.path(R.home("doc"), "html", "logo.jpg")
  with_image <- rep(list(fpar("t", external_img(img, width = .2, height = .2))), 3)
  w <- character(0)
  withCallingHandlers(
    sheet_write_cells(x, with_image, sheet = sheet, rows = 1:3, cols = rep(1, 3)),
    warning = function(cnd) {
      w <<- c(w, conditionMessage(cnd))
      invokeRestart("muffleWarning")
    }
  )
  expect_length(w, 1)
  expect_match(w, "image (3)", fixed = TRUE)
})

test_that("wrong inputs are refused with a message", {
  x <- read_xlsx()
  sheet <- sheet_names(x)[1]
  expect_error(sheet_write_cells(x, list("a"), sheet = sheet, rows = 1, cols = 1), "list of paragraphs")
  expect_error(sheet_write_cells(x, paragraphs, sheet = sheet, rows = 1:3, cols = 1:4), "one value per paragraph")
  expect_error(sheet_write_cells(x, paragraphs, sheet = sheet, rows = rows, cols = cols, fp_c = list(fp_cell())), "one per paragraph")
  expect_error(sheet_write_cells(x, paragraphs, sheet = sheet, rows = c(0, 1, 2, 3), cols = cols), "whole numbers")
})

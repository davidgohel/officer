# Extracted from test-xlsx-primitives.R:120

# setup ------------------------------------------------------------------------
library(testthat)
test_env <- simulate_test_env(package = "officer", path = "..")
attach(test_env, warn.conflicts = FALSE)

# prequel ----------------------------------------------------------------------
sheet_xml <- function(x, part = "xl/worksheets/sheet1.xml") {
  f <- print(x, target = tempfile(fileext = ".xlsx"))
  d <- tempfile()
  unpack_folder(f, d)
  paste(readLines(file.path(d, part), warn = FALSE), collapse = "")
}

# test -------------------------------------------------------------------------
x <- read_xlsx()
sheet <- sheet_names(x)[1]
expect_warning(
    x <- sheet_write_data(x, data.frame(v = c(1, Inf, -Inf, NaN)), sheet = sheet),
    "2 infinite values left out"
  )

# Extracted from test-xlsx.R:21

# setup ------------------------------------------------------------------------
library(testthat)
test_env <- simulate_test_env(package = "officer", path = "..")
attach(test_env, warn.conflicts = FALSE)

# prequel ----------------------------------------------------------------------
new_xlsx <- function() {
  x <- read_xlsx()
  sheet_remove(x, sheet = sheet_names(x)[1])
}

# test -------------------------------------------------------------------------
doc <- new_xlsx()
doc <- add_sheet(doc, label = "sheet1")
doc <- sheet_select(doc, sheet = "sheet1")
sheet_id <- doc$worksheets$get_sheet_id("sheet1")

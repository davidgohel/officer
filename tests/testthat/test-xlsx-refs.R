test_that("a sheet name is quoted when Excel wants it", {
  plain <- c("Sheet1", "Feuil1", "_x", "data_2026")
  expect_equal(unname(vapply(plain, xlsx_sheet_ref, "")), plain)
  quoted <- c(
    "my sheet" = "'my sheet'",
    "it's" = "'it''s'",
    "a&b" = "'a&b'",
    "A1" = "'A1'",
    "XFD1" = "'XFD1'",
    "R1C1" = "'R1C1'",
    "1abc" = "'1abc'",
    "true" = "'true'",
    "R\u00e9sultats" = "'R\u00e9sultats'"
  )
  expect_equal(vapply(names(quoted), xlsx_sheet_ref, ""), quoted)
  expect_error(xlsx_sheet_ref(""), "empty string")
  expect_error(xlsx_sheet_ref(NA_character_), "NA")
  expect_error(xlsx_sheet_ref(c("a", "b")), "single string")
})

test_that("a cell or a range is referred to, with its sheet", {
  expect_equal(xlsx_range_ref("Sheet1", 1, 2), "Sheet1!$B$1")
  expect_equal(xlsx_range_ref("it's", 2, 1, 3, 1), "'it''s'!$A$2:$A$3")
  expect_equal(xlsx_range_ref(NULL, 2, 1, 3, 2, absolute = FALSE), "A2:B3")
  expect_equal(xlsx_range_ref(NULL, 1048576, 16384), "$XFD$1048576")
  expect_error(xlsx_range_ref(NULL, 3, 1, 2, 1), "comes before")
  expect_error(xlsx_range_ref(NULL, 0, 1), "from_row|start_row")
})

test_that("columns are given their letters", {
  expect_equal(
    xlsx_col_letters(c(1, 26, 27, 52, 703, 16384)),
    c("A", "Z", "AA", "AZ", "AAA", "XFD")
  )
  expect_error(xlsx_col_letters(0), "1 to 16384")
  expect_error(xlsx_col_letters(16385), "1 to 16384")
  expect_error(xlsx_col_letters(1.5), "1 to 16384")
})

test_that("a sheet name is checked as add_sheet() checks it", {
  expect_invisible(xlsx_check_sheet_name("Results"))
  expect_error(xlsx_check_sheet_name("a/b"), "holds")
  expect_error(xlsx_check_sheet_name(strrep("a", 32)), "31 at most")
  expect_error(xlsx_check_sheet_name("History"), "keeps the name")
})

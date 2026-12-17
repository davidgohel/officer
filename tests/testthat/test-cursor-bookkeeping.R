# `officer_cursor$nodes_names` must stay in the order of the blocks of the
# body: `cursor_delete()` reads the name at the cursor, so a list out of order
# made `body_remove()` fail with "x$nodes_names[x$which] == what is not TRUE".

body_names <- function(doc) {
  xml2::xml_name(xml2::xml_find_all(
    doc$doc_obj$get(),
    "/w:document/w:body/*",
    ns = c(w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main")
  ))
}

# the names of the cursor, plus the sectPr the cursor leaves out
cursor_names <- function(doc) {
  c(doc$officer_cursor$nodes_names, "sectPr")
}

expect_cursor_in_order <- function(doc) {
  expect_identical(cursor_names(doc), body_names(doc))
  doc
}

test_that("the names of the cursor follow the blocks added at the end", {
  doc <- read_docx()
  doc <- expect_cursor_in_order(body_add_par(doc, "A"))
  doc <- expect_cursor_in_order(body_add_table(doc, head(iris, 2)))
  doc <- expect_cursor_in_order(body_add_par(doc, "C"))
})

test_that("the names of the cursor follow a block inserted in the middle", {
  doc <- read_docx()
  doc <- body_add_par(doc, "A")
  doc <- body_add_table(doc, head(iris, 2))
  doc <- body_add_par(doc, "C")

  doc <- cursor_begin(doc)
  doc <- expect_cursor_in_order(body_add_par(
    doc,
    "after the first",
    pos = "after"
  ))
  expect_identical(body_names(doc)[1:3], c("p", "p", "tbl"))

  doc <- cursor_end(doc)
  doc <- expect_cursor_in_order(body_add_table(
    doc,
    head(iris, 1),
    pos = "before"
  ))
})

test_that("a block inserted before the first one is first", {
  doc <- read_docx()
  doc <- body_add_par(doc, "A")
  doc <- body_add_table(doc, head(iris, 2))
  doc <- cursor_begin(doc)
  doc <- expect_cursor_in_order(body_add_table(
    doc,
    head(iris, 1),
    pos = "before"
  ))
  expect_identical(body_names(doc), c("tbl", "p", "tbl", "sectPr"))
  # the cursor names the block inserted
  expect_identical(
    doc$officer_cursor$nodes_names[[doc$officer_cursor$which]],
    "tbl"
  )
})

test_that("body_remove() works after an insertion in the middle", {
  doc <- read_docx()
  doc <- body_add_par(doc, "A")
  doc <- body_add_table(doc, head(iris, 2))
  doc <- body_add_par(doc, "C")
  doc <- cursor_begin(doc)
  doc <- body_add_par(doc, "inserted", pos = "after")
  doc <- cursor_end(doc)

  doc <- expect_cursor_in_order(body_remove(doc))
  expect_identical(body_names(doc), c("p", "p", "tbl", "sectPr"))
})

test_that("body_remove() works after an insertion at the beginning", {
  doc <- read_docx()
  doc <- body_add_par(doc, "A")
  doc <- body_add_table(doc, head(iris, 2))
  doc <- cursor_begin(doc)
  doc <- body_add_par(doc, "inserted", pos = "before")
  doc <- expect_cursor_in_order(body_remove(doc))
  expect_identical(body_names(doc), c("p", "tbl", "sectPr"))
})

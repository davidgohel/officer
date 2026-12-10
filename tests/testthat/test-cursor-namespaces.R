# `ooxml_on_cursor()` passes `ns =` to its query. Without it, xml2 calls
# `xml_ns()` for every query, which walks the whole document to collect its
# namespace declarations and does not deduplicate them: the cost grows with
# the number of declarations, and each block inserted by `body_add_*()` adds
# five of them (officer #738). Passing the namespaces also binds the prefix by
# URI, so the query no longer depends on the prefix the document itself uses.

local_wml <- c(
  w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
)

test_that("the cursor resolves to the same node as the unqualified query", {
  doc <- read_docx()
  doc <- body_add_par(doc, "un")
  doc <- body_add_table(doc, head(iris, 2))
  doc <- body_add_par(doc, "deux")
  body <- doc$doc_obj$get()
  cursor <- doc$officer_cursor
  names_in_order <- xml2::xml_name(
    xml2::xml_find_all(body, "/w:document/w:body/*", ns = local_wml)
  )

  for (i in seq_along(cursor$nodes_names)) {
    cursor$which <- i
    node <- ooxml_on_cursor(cursor, body)
    unqualified <- xml2::xml_find_first(body, as.character(cursor))
    expect_false(inherits(node, "xml_missing"))
    expect_identical(xml2::xml_path(node), xml2::xml_path(unqualified))
    expect_identical(xml2::xml_name(node), names_in_order[[i]])
  }
})

test_that("an empty cursor gives NULL", {
  cursor <- structure(
    list(nodes_names = character(), which = 0L),
    class = "officer_cursor"
  )
  expect_null(ooxml_on_cursor(cursor, read_docx()$doc_obj$get()))
})

test_that("the cursor holds when the document uses another prefix", {
  # No Word document does this, but it is what `ns =` guarantees: the prefixes
  # of the query are bound to URIs, not to the prefixes of the document.
  body <- xml2::read_xml(sprintf(
    "<ww:document xmlns:ww=\"%s\"><ww:body><ww:p/><ww:tbl/></ww:body></ww:document>",
    local_wml[["w"]]
  ))
  cursor <- structure(
    list(nodes_names = c("p", "tbl"), which = 2L),
    class = "officer_cursor"
  )
  node <- ooxml_on_cursor(cursor, body)
  expect_identical(xml2::xml_name(node), "tbl")

  # the unqualified form, which the function used before, cannot find it
  expect_warning(
    unqualified <- xml2::xml_find_first(body, as.character(cursor)),
    "namespace"
  )
  expect_true(inherits(unqualified, "xml_missing"))
})

test_that("a wrong cursor position is an error", {
  doc <- read_docx()
  doc <- body_add_par(doc, "un")
  cursor <- doc$officer_cursor
  cursor$which <- 99L
  expect_error(
    ooxml_on_cursor(cursor, doc$doc_obj$get()),
    "cursor does not correspond to any node"
  )
})

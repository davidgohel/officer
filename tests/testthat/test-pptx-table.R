test_that("ph_with_table", {
  x <- read_pptx()
  x <- add_slide(x, "Title and Content", master = "Office Theme")
  x <- ph_with(x, value = iris, location = ph_location_type(type = "body"))
  xmldoc <- x$slide$get_slide(1)$get()
  xml_tab <- xml_find_all(
    xmldoc,
    xpath = "p:cSld/p:spTree/p:graphicFrame/a:graphic/a:graphicData/a:tbl"
  )
  expect_false(inherits(xml_tab, "xml_missing"))
})

test_that("pml structure", {
  x <- read_pptx()
  x <- add_slide(x, "Title and Content", master = "Office Theme")
  x <- ph_with(x, value = mtcars, location = ph_location_type(type = "body"))
  xmldoc <- x$slide$get_slide(1)$get()

  xml_tr <- xml_find_all(
    xmldoc,
    xpath = "p:cSld/p:spTree/p:graphicFrame/a:graphic/a:graphicData/a:tbl/a:tr"
  )
  expect_length(xml_tr, nrow(mtcars) + 1)
  expect_equal(length(unique(xml_attr(xml_tr, "h"))), 1)
  expect_true(all(grepl("^[0-9]+$", xml_attr(xml_tr, "h"))))

  xml_tr <- xml_find_all(
    xmldoc,
    xpath = "p:cSld/p:spTree/p:graphicFrame/a:graphic/a:graphicData/a:tbl/a:tr/a:tc"
  )
  expect_length(xml_tr, (nrow(mtcars) + 1) * ncol(mtcars))
})

test_that("merges written as XML booleans are read, true and 1 alike", {
  # hMerge and vMerge are xsd:boolean: flextable writes "true", other tools
  # "1", and "false" or "0" says the cell is not merged.
  cell <- function(txt, at = "") {
    sprintf(
      "<a:tc%s><a:txBody><a:bodyPr/><a:p><a:r><a:t>%s</a:t></a:r></a:p></a:txBody></a:tc>",
      at, txt
    )
  }
  row <- function(...) paste0("<a:tr h=\"300000\">", ..., "</a:tr>")
  frame <- paste0(
    "<p:graphicFrame xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"",
    " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">",
    "<a:graphic><a:graphicData><a:tbl>",
    "<a:tblGrid><a:gridCol w=\"1\"/><a:gridCol w=\"1\"/><a:gridCol w=\"1\"/></a:tblGrid>",
    row(cell("x", " rowSpan=\"2\""), cell("p"), cell("1")),
    row(cell("", " vMerge=\"true\""), cell("q", " gridSpan=\"2\""), cell("", " hMerge=\"true\"")),
    row(cell("y", " rowSpan=\"2\""), cell("r", " gridSpan=\"2\""), cell("", " hMerge=\"1\"")),
    row(cell("", " vMerge=\"1\""), cell("s", " vMerge=\"false\""), cell("t", " hMerge=\"0\"")),
    "</a:tbl></a:graphicData></a:graphic></p:graphicFrame>"
  )
  node <- xml2::read_xml(frame)
  expect_no_warning(tab <- officer:::pptxtable_as_tibble(node))
  tab <- tab[order(tab$row_id, tab$cell_id), ]
  expect_equal(tab$row_span, c(2L, 1L, 1L, 0L, 1L, 1L, 2L, 1L, 1L, 0L, 1L, 1L))
  expect_equal(tab$col_span, c(1L, 1L, 1L, 1L, 2L, 0L, 1L, 2L, 0L, 1L, 1L, 1L))
  # a cell covered by a merge has no text, one said not merged keeps its own
  expect_equal(tab$text[c(4, 6, 9, 10, 11, 12)], c(NA, NA, NA, NA, "s", "t"))
})

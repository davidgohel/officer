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

test_that("cell and paragraph sides are written in the order of the schema", {
  b <- fp_border(width = 1)
  wml <- format(fp_cell(border = b, margin = 2), type = "wml")
  sides <- regmatches(wml, gregexpr("<w:(top|left|bottom|right) ", wml))[[1]]
  expect_equal(gsub("<w:| ", "", sides), rep(c("top", "left", "bottom", "right"), 2))
  ppr <- format(fp_par(border = b), type = "wml")
  sides <- regmatches(ppr, gregexpr("<w:(top|left|bottom|right) w:val", ppr))[[1]]
  expect_equal(gsub("<w:| w:val", "", sides), c("top", "left", "bottom", "right"))
})

test_that("paragraph, table and section properties follow the order of the schema", {
  ppr <- format(fp_par(border = fp_border(width = 1), shading.color = "red", keep_with_next = TRUE), type = "wml")
  tags <- regmatches(ppr, gregexpr("<w:(pStyle|keepNext|pBdr|shd|spacing|ind|jc)\\b", ppr))[[1]]
  expect_equal(gsub("<w:", "", tags), c("pStyle", "keepNext", "pBdr", "shd", "spacing", "ind", "jc"))
  sect <- to_wml(prop_section(page_size = page_size(), page_margins = page_mar(), type = "continuous"))
  tags <- regmatches(sect, gregexpr("<w:(type|pgSz|pgMar|cols)\\b", sect))[[1]]
  expect_equal(gsub("<w:", "", tags), c("type", "pgSz", "pgMar", "cols"))
  tbl <- to_wml(prop_table(layout = table_layout("autofit"), width = table_width(1)))
  tags <- regmatches(tbl, gregexpr("<w:(tblStyle|tblW|jc|tblLayout|tblLook)\\b", tbl))[[1]]
  expect_equal(gsub("<w:", "", tags)[tags != "<w:tblStyle"], c("tblW", "jc", "tblLayout", "tblLook"))
})

test_that("print() drops its markers and writes empty references empty", {
  x <- read_docx()
  x <- body_add_fpar(x, fpar(ftext("a"), run_comment(cmt = block_list("note"), run = ftext("b"))))
  x <- body_add_fpar(x, fpar(ftext("c"), run_footnote(x = block_list("pied"))))
  f <- tempfile(fileext = ".docx")
  print(x, target = f)
  d <- tempfile()
  utils::unzip(f, files = "word/document.xml", exdir = d)
  xml <- paste(readLines(file.path(d, "word/document.xml"), warn = FALSE), collapse = "\n")
  expect_no_match(xml, "w:officer=", fixed = TRUE)
  expect_match(xml, "<w:commentReference w:id=\"[0-9]+\"/>")
  expect_match(xml, "<w:footnoteReference w:id=\"[0-9]+\"/>")
  expect_no_match(xml, "<w:(comment|footnote|header|footer)Reference[^>]*[^/]>\\s*</w:")
})

test_that("an autofit table has a grid, without widths", {
  x <- to_wml(block_table(data.frame(a = 1, b = 2), properties = prop_table(layout = table_layout("autofit"))))
  expect_match(x, "<w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>", fixed = TRUE)
})

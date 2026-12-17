source("utils.R")

get_wml_node <- function(x) {
  xml_ <- to_wml(x)
  read_xml(wml_str(xml_))
}
get_pml_node <- function(x) {
  xml_ <- pml_str(to_pml(x))
  read_xml(xml_)
}

test_that("fpar content", {
  fp <- fpar(
    ftext("toto", shortcuts$fp_bold()),
    ftext("titi", shortcuts$fp_italic())
  )
  fp <- fpar(ftext("toto", fp_text(font.size = 9)), "titi")
  fp <- update(fp, fp_t = fp_text(bold = TRUE, font.size = 9))
  df <- as.data.frame(fp)
  expect_equal(df$value, c("toto", "titi"))
  expect_equal(df$size, c(9, 9))
  expect_equal(df$bold, c(FALSE, TRUE))
  expect_equal(df$italic, c(FALSE, FALSE))
})


test_that("fpar wml", {
  fp <- fpar(
    ftext("toto", shortcuts$fp_bold()),
    ftext("titi", shortcuts$fp_italic())
  )
  node <- get_wml_node(fp)

  expect_equal(xml_text(node), "tototiti")
  expect_equal(xml_text(xml_find_all(node, "//w:r/w:t")), c("toto", "titi"))
  val <- xml_attr(xml_find_all(node, "//w:pPr/w:jc"), "val")
  expect_equal(val, "left")

  fp <- update(fp, fp_p = fp_par(text.align = "center"))
  node <- get_wml_node(fp)
  val <- xml_find_all(node, "//w:pPr/w:jc")
  val <- xml_attr(val, "val")
  expect_equal(val, "center")

  fp <- fpar(
    ftext("pi", fp_text()),
    ftext(" = ", fp_text(italic = TRUE)),
    pi
  )
  fp <- update(fp, fp_t = fp_text(bold = TRUE))
  node <- get_wml_node(fp)
  italic <- xml_find_all(node, "//w:r/w:rPr")
  italic <- xml_child(italic, "w:i")
  italic <- xml_attr(italic, "val") %in% "true"

  bold <- xml_find_all(node, "//w:r/w:rPr")
  bold <- xml_child(bold, "w:b")
  bold <- xml_attr(bold, "val") %in% "true"

  expect_equal(italic, c(FALSE, TRUE, FALSE))
  expect_equal(bold, c(FALSE, FALSE, TRUE))
})


test_that("fpar pml", {
  fp <- fpar(
    ftext("toto", shortcuts$fp_bold()),
    ftext("titi", shortcuts$fp_italic())
  )
  node <- get_pml_node(fp)

  expect_equal(xml_text(node), "tototiti")
  expect_equal(xml_text(xml_find_all(node, "//a:r/a:t")), c("toto", "titi"))
  expect_equal(xml_attr(xml_find_all(node, "//a:r/a:rPr"), "b"), c("1", "0"))
  expect_equal(xml_attr(xml_find_all(node, "//a:r/a:rPr"), "i"), c("0", "1"))
  val <- xml_attr(xml_find_all(node, "//a:p/a:pPr"), "algn")
  expect_equal(val, "l")

  fp <- update(fp, fp_p = fp_par(text.align = "center"))
  node <- get_pml_node(fp)
  val <- xml_attr(xml_find_all(node, "//a:p/a:pPr"), "algn")
  expect_equal(val, "ctr")
})


test_that("fpar css", {
  fp <- fpar(
    ftext("toto", shortcuts$fp_bold()),
    ftext("titi", shortcuts$fp_italic())
  )
  node <- read_xml(to_html(fp))

  expect_equal(xml_text(node), "tototiti")
  expect_equal(xml_text(xml_find_all(node, "//span")), c("toto", "titi"))
  bold <- xml_attr(xml_find_all(node, "//span"), "style")
  bold <- has_css_attr(bold, atname = "font-weight", value = "bold")
  expect_equal(bold, c(TRUE, FALSE))

  italic <- xml_attr(xml_find_all(node, "//span"), "style")
  italic <- has_css_attr(italic, atname = "font-style", value = "italic")
  expect_equal(italic, c(FALSE, TRUE))

  val <- xml_attr(xml_find_all(node, "//p"), "style")
  val <- has_css_attr(val, atname = "text-align", value = "left")
  expect_true(val)

  fp <- update(fp, fp_p = fp_par(text.align = "center"))
  node <- read_xml(to_html(fp))
  val <- xml_attr(xml_find_all(node, "//p"), "style")
  val <- has_css_attr(val, atname = "text-align", value = "center")
  expect_true(val)
})

test_that("fp_mark formats the paragraph mark in Word and RTF", {
  # by default, nothing is written for the paragraph mark, even with fp_t
  for (x in list(
    fpar("text"),
    fpar("text", fp_t = fp_text_lite(bold = TRUE))
  )) {
    expect_false(grepl("<w:pPr>.*<w:rPr>.*</w:pPr>", to_wml(x)))
  }
  # fp_t is not used for the paragraph mark (a shading without color is fine)
  expect_no_error(to_wml(fpar(
    ftext("x", fp_text_lite(color = "black")),
    fp_t = fp_text_lite(shading.color = "yellow")
  )))

  # an empty hidden paragraph of 1 point
  sep <- fpar(fp_mark = fp_text_lite(hidden = TRUE, font.size = 1))
  doc <- read_xml(paste0(
    "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">",
    to_wml(sep),
    "</w:document>"
  ))
  mark <- xml_find_first(doc, "//w:p/w:pPr/w:rPr")
  expect_false(inherits(mark, "xml_missing"))
  expect_false(inherits(xml_find_first(mark, "w:vanish"), "xml_missing"))
  expect_identical(xml_attr(xml_find_first(mark, "w:sz"), "val"), "2")
  expect_match(to_rtf(sep), "\\v\\fs2 \\par}", fixed = TRUE)
  expect_false(grepl("\\v", to_rtf(fpar("a")), fixed = TRUE))

  # a shading of the paragraph mark is not used
  expect_no_error(to_wml(fpar(
    "a",
    fp_mark = fp_text_lite(shading.color = "yellow")
  )))
  # the mark of a paragraph with a Word style
  styled <- to_wml(
    fpar("a", fp_mark = fp_text_lite(bold = TRUE)),
    style_id = "Heading1"
  )
  expect_match(
    styled,
    "<w:pStyle w:val=\"Heading1\"/><w:rPr>.*</w:rPr></w:pPr>"
  )
  # update() and checks
  x <- update(fpar("a"), fp_mark = fp_text_lite(hidden = TRUE))
  expect_true(x$fp_mark$hidden)
  expect_error(fpar("a", fp_mark = fp_par()), "Expected `NULL` or <fp_text>")
})

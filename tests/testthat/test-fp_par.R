source("utils.R")

test_that("fp_par", {
  expect_error(fp_par(text.align = "glop"), '"glop" is not one of')
  expect_error(
    fp_par(padding = -2),
    "`padding` is -2"
  )
  expect_error(
    fp_par(border = fp_text()),
    "Expected <fp_border> but got <fp_text>"
  )
  expect_error(
    fp_par(shading.color = "#340F2A78d"),
    "is not a colour"
  )
  x <- fp_par()
  x <- update(
    x,
    padding = 3,
    text.align = "center",
    shading.color = "#340F2A78",
    border = fp_border(color = "red")
  )
  expect_equal(x$shading.color, "#340F2A78")
  expect_equal(x$padding.bottom, 3)
  expect_equal(x$padding.left, 3)
  expect_equal(x$border.bottom, fp_border(color = "red"))
})


test_that("print fp_par", {
  x <- fp_par()
  expect_output(print(x))
})

get_ppr <- function(x) {
  str <- format(x, type = "pml")
  doc <- as_xml_document(pml_str(str))
  xml_find_first(doc, "a:pPr")
}

test_that("format pml fp_par", {
  x <- fp_par(text.align = "left")
  node <- get_ppr(x)
  expect_equal(xml_attr(node, "algn"), "l")
  x <- update(x, text.align = "center")
  node <- get_ppr(x)
  expect_equal(xml_attr(node, "algn"), "ctr")
  x <- update(x, text.align = "right")
  node <- get_ppr(x)
  expect_equal(xml_attr(node, "algn"), "r")
  x <- update(x, padding = 3, padding.bottom = 0)
  node <- get_ppr(x)
  expect_equal(xml_attr(xml_child(node, "a:spcBef/a:spcPts"), "val"), "300")
  expect_equal(xml_attr(xml_child(node, "a:spcAft/a:spcPts"), "val"), "0")
  expect_equal(xml_attr(node, "marL"), as.character(12700 * 3))
  expect_equal(xml_attr(node, "marR"), as.character(12700 * 3))
})

test_that("format pml fp_par_lite", {
  x <- fp_par_lite()
  expect_equal(ppr_pml(x), "<a:pPr><a:buNone/></a:pPr>")
  x <- fp_par_lite(text.align = "left")
  expect_equal(ppr_pml(x), "<a:pPr algn=\"l\"><a:buNone/></a:pPr>")
})

test_that("format wml fp_par_lite", {
  x <- fp_par_lite()
  expect_equal(ppr_wml(x), "<w:pPr></w:pPr>")
  x <- fp_par_lite(text.align = "left")
  expect_equal(ppr_wml(x), "<w:pPr><w:jc w:val=\"left\"/></w:pPr>")
})


test_that("format css fp_par", {
  x <- fp_par(text.align = "left")
  expect_true(has_css_attr(x, "text-align", "left"))
  x <- update(x, text.align = "center")
  expect_true(has_css_attr(x, "text-align", "center"))
  x <- update(x, text.align = "right")
  expect_true(has_css_attr(x, "text-align", "right"))
  x <- update(x, padding = 3, padding.bottom = 0)
  expect_true(has_css_attr(x, "padding-top", "3pt"))
  expect_true(has_css_attr(x, "padding-bottom", "0pt"))
  expect_true(has_css_attr(x, "padding-right", "3pt"))
  expect_true(has_css_attr(x, "padding-left", "3pt"))

  x <- update(x, shading.color = "#00FF0099")
  expect_true(has_css_color(x, "background-color", "rgba\\(0,255,0,0.60\\)"))
})


is_align <- function(x, align) {
  xml_ <- format(x, type = "wml")
  doc <- read_xml(wml_str(xml_))
  val <- xml_attr(xml_find_first(doc, "/w:document/w:pPr/w:jc"), "val")
  val == align
}


test_that("wml text align", {
  x <- fp_par(text.align = "center")
  expect_true(is_align(x, align = "center"))

  x <- update(x, text.align = "left")
  expect_true(is_align(x, align = "left"))

  x <- update(x, text.align = "right")
  expect_true(is_align(x, align = "right"))

  x <- update(x, text.align = "justify")
  expect_true(is_align(x, align = "both"))
})


get_padding <- function(x, align) {
  xml_ <- format(x, type = "wml")
  doc <- read_xml(wml_str(xml_))
  after <- xml_attr(xml_find_first(doc, "/w:document/w:pPr/w:spacing"), "after")
  before <- xml_attr(
    xml_find_first(doc, "/w:document/w:pPr/w:spacing"),
    "before"
  )
  left <- xml_attr(xml_find_first(doc, "/w:document/w:pPr/w:ind"), "left")
  right <- xml_attr(xml_find_first(doc, "/w:document/w:pPr/w:ind"), "right")
  out <- as.integer(c(after, before, left, right)) / 20
  names(out) <- c("bottom", "top", "left", "right")
  out
}

test_that("wml padding", {
  x <- fp_par(padding = 2)
  expect_equal(
    get_padding(x),
    c("bottom" = 2, "top" = 2, "left" = 2, "right" = 2)
  )

  x <- fp_par(padding = 2, padding.top = 5)
  expect_equal(
    get_padding(x),
    c("bottom" = 2, "top" = 5, "left" = 2, "right" = 2)
  )

  x <- fp_par(padding = 2, padding.bottom = 5)
  expect_equal(
    get_padding(x),
    c("bottom" = 5, "top" = 2, "left" = 2, "right" = 2)
  )
})

test_that("wml first_line / hanging indent", {
  # default: neither first_line nor hanging -> legacy firstLine="0"
  x <- fp_par()
  wml <- format(x, type = "wml")
  expect_match(wml, "w:firstLine=\"0\" w:firstLineChars=\"0\"", fixed = TRUE)

  # hanging > 0 -> w:hanging
  x <- fp_par(padding.left = 40, hanging = 20)
  wml <- format(x, type = "wml")
  expect_match(wml, "w:hanging=\"400\"", fixed = TRUE)
  expect_false(grepl("w:firstLine", wml))

  # first_line > 0 -> w:firstLine
  x <- fp_par(padding.left = 40, first_line = 15)
  wml <- format(x, type = "wml")
  expect_match(wml, "w:firstLine=\"300\"", fixed = TRUE)
  expect_false(grepl("w:hanging", wml))

  # hanging wins if both are provided
  x <- fp_par(padding.left = 40, first_line = 15, hanging = 20)
  wml <- format(x, type = "wml")
  expect_match(wml, "w:hanging=\"400\"", fixed = TRUE)
  expect_false(grepl("w:firstLine", wml))
})

test_that("pml first_line / hanging indent", {
  x <- fp_par(hanging = 20)
  pml <- format(x, type = "pml")
  expect_match(pml, "indent=\"-254000\"", fixed = TRUE)

  x <- fp_par(first_line = 15)
  pml <- format(x, type = "pml")
  expect_match(pml, "indent=\"190500\"", fixed = TRUE)

  x <- fp_par()
  pml <- format(x, type = "pml")
  expect_match(pml, "indent=\"0\"", fixed = TRUE)
})

test_that("css first_line / hanging indent", {
  x <- fp_par(hanging = 20)
  css <- format(x, type = "html")
  expect_match(css, "text-indent:-20pt;", fixed = TRUE)

  x <- fp_par(first_line = 15)
  css <- format(x, type = "html")
  expect_match(css, "text-indent:15pt;", fixed = TRUE)

  x <- fp_par()
  css <- format(x, type = "html")
  expect_false(grepl("text-indent:", css))
})

test_that("rtf first_line / hanging indent", {
  x <- fp_par(padding.left = 40, hanging = 20)
  rtf <- format(x, type = "rtf")
  expect_match(rtf, "\\fi-400", fixed = TRUE)

  x <- fp_par(padding.left = 40, first_line = 15)
  rtf <- format(x, type = "rtf")
  expect_match(rtf, "\\fi300", fixed = TRUE)

  # default (fp_par() triggers padding.left=0 via padding=0 default)
  x <- fp_par()
  rtf <- format(x, type = "rtf")
  expect_match(rtf, "\\fi0", fixed = TRUE)
})

test_that("validate_indent rejects bad inputs", {
  expect_error(fp_par(hanging = "a"), "Expected a number|one is expected")
  expect_error(
    fp_par(first_line = c(1, 2)),
    "Expected a number|one is expected"
  )
  # NA is explicitly OK (default)
  expect_silent(fp_par(hanging = NA))
})

test_that("wml shading.color", {
  x <- fp_par(shading.color = "#FF0000")

  xml_ <- format(x, type = "wml")
  doc <- read_xml(wml_str(xml_))
  shd <- xml_attr(xml_find_first(doc, "/w:document/w:pPr/w:shd"), "fill")
  expect_equal(shd, "FF0000")
})

test_that("fp_par_lite", {
  wml <- format(fp_par_lite(), type = "wml")
  expect_equal(wml, "<w:pPr></w:pPr>")
  wml <- format(fp_par_lite(word_style = "dummy"), type = "wml")
  expect_equal(wml, "<w:pPr><w:pStyle w:pstlname=\"dummy\"/></w:pPr>")
  wml <- format(fp_par_lite(text.align = "center"), type = "wml")
  expect_equal(wml, "<w:pPr><w:jc w:val=\"center\"/></w:pPr>")
  wml <- format(
    fp_par_lite(word_style = "dummy", text.align = "center"),
    type = "wml"
  )
  expect_equal(
    wml,
    "<w:pPr><w:pStyle w:pstlname=\"dummy\"/><w:jc w:val=\"center\"/></w:pPr>"
  )
})

test_that("page break before", {
  fp <- fp_par(page_break_before = TRUE)
  expect_match(format(fp, type = "wml"), "<w:pageBreakBefore/>", fixed = TRUE)
  expect_match(format(fp, type = "rtf"), "\\pagebb", fixed = TRUE)
  expect_match(format(fp, type = "html"), "break-before:page;", fixed = TRUE)
  # nothing is written without a page break
  for (x in list(
    fp_par(),
    fp_par_lite(),
    update(fp, page_break_before = FALSE)
  )) {
    expect_false(grepl(
      "pageBreakBefore",
      format(x, type = "wml"),
      fixed = TRUE
    ))
    expect_false(grepl("pagebb", format(x, type = "rtf"), fixed = TRUE))
  }
  for (x in list(
    fp_par(),
    fp_par_lite(),
    update(fp, page_break_before = FALSE)
  )) {
    expect_false(grepl("break-before", format(x, type = "html"), fixed = TRUE))
  }
  expect_true(is.na(fp_par_lite()$page_break_before))
  expect_true(fp_par_lite(page_break_before = TRUE)$page_break_before)
  # with keep_with_next and a Word style
  x <- fpar(
    "Title",
    fp_p = fp_par(page_break_before = TRUE, keep_with_next = TRUE)
  )
  expect_match(to_wml(x), "<w:keepNext/><w:pageBreakBefore/>", fixed = TRUE)
  expect_error(
    fp_par(page_break_before = "yes"),
    "Incorrect input for `page_break_before`"
  )
})

test_that("css of a paragraph only writes the properties that are set", {
  expect_identical(format(fp_par_lite(), type = "html"), "margin:0pt;")
  expect_identical(
    format(fp_par_lite(text.align = "center", padding.top = 4), type = "html"),
    "margin:0pt;text-align:center;padding-top:4pt;"
  )
  # a paragraph made with fp_par_lite() renders in HTML
  expect_match(
    to_html(fpar("a", fp_p = fp_par_lite(text.align = "center"))),
    "<p style=\"margin:0pt;text-align:center;\">",
    fixed = TRUE
  )
  # all the properties of fp_par() are still written
  css <- format(fp_par(), type = "html")
  for (prop in c(
    "text-align:left;",
    "border-bottom:",
    "padding-right:0pt;",
    "line-height: 1;",
    "background-color:transparent;"
  )) {
    expect_match(css, prop, fixed = TRUE)
  }
})

test_that("ppr_pml writes the tab stops of a paragraph", {
  tabs <- fp_tabs(fp_tab(1, "left"), fp_tab(2.5, "decimal"), fp_tab(4, "right"), fp_tab(5, "center"))
  x <- ppr_pml(fp_par(tabs = tabs))
  expect_match(
    x,
    paste0(
      "<a:buNone/><a:tabLst><a:tab pos=\"914400\" algn=\"l\"/>",
      "<a:tab pos=\"2286000\" algn=\"dec\"/><a:tab pos=\"3657600\" algn=\"r\"/>",
      "<a:tab pos=\"4572000\" algn=\"ctr\"/></a:tabLst></a:pPr>"
    ),
    fixed = TRUE
  )
  expect_no_match(ppr_pml(fp_par()), "tabLst", fixed = TRUE)
})

test_that("a tab and a line break are written on a slide", {
  p <- fpar("a", run_tab(), "b", run_linebreak(), "c")
  x <- to_pml(p)
  expect_match(x, "<a:r><a:t>\t</a:t></a:r>", fixed = TRUE)
  expect_match(x, "<a:br/>", fixed = TRUE)

  doc <- add_slide(read_pptx(), "Title and Content")
  doc <- ph_with(doc, p, location = ph_location_type("body"))
  xml <- doc$slide$get_slide(id = 1)$get()
  expect_length(xml_find_all(xml, "//a:br"), 1)
})

test_that("a slide paragraph writes its first-line indent with its margin", {
  x <- officer:::ppr_pml(fp_par(padding.left = 20))
  expect_match(x, "marL=\"254000\" marR=\"0\" indent=\"0\"", fixed = TRUE)
})

test_that("Word runs on a slide: kept text, left out with a warning, or dropped", {
  p <- fpar(
    run_bookmark("b", ftext("SIGNET")), run_comment(cmt = block_list("c"), run = ftext("COMMENTE")),
    run_wordtext("STYLE", "Strong"), run_footnote(x = block_list("n")), run_word_field("PAGE"),
    run_autonum(), run_reference("b"), run_pagebreak(), run_columnbreak()
  )
  x <- add_slide(read_pptx(), layout = "Blank", master = "Office Theme")
  expect_warning(
    x <- ph_with(x, p, location = ph_location(left = 1, top = 1, width = 6, height = 2)),
    "comment \\(1\\), footnote \\(1\\), field \\(1\\), automatic number \\(1\\), cross-reference \\(1\\)",
    class = "officer_left_out_runs"
  )
  xml <- as.character(x$slide$get_slide(1)$get())
  expect_match(xml, "SIGNET", fixed = TRUE)
  expect_match(xml, "COMMENTE", fixed = TRUE)
  expect_match(xml, "STYLE", fixed = TRUE)
})

test_that("Word runs without any lost request say nothing on a slide", {
  p <- fpar(run_bookmark("b", ftext("x")), run_pagebreak(), run_wordtext("y", "Strong"))
  x <- add_slide(read_pptx(), layout = "Blank", master = "Office Theme")
  expect_no_warning(ph_with(x, p, location = ph_location(left = 1, top = 1, width = 6, height = 2)))
})

test_that("a high ANSI font is said left out of a slide", {
  x <- add_slide(read_pptx(), layout = "Blank", master = "Office Theme")
  loc <- ph_location(left = 1, top = 1, width = 6, height = 2)
  p <- fpar(ftext("été", fp_text_lite(font.family = "Arial", hansi.family = "Courier New")))
  expect_warning(ph_with(x, p, location = loc), "high ANSI font", class = "officer_left_out_style")
  same <- fpar(ftext("été", fp_text(font.family = "Arial", hansi.family = "Arial")))
  expect_no_warning(ph_with(x, same, location = loc))
})

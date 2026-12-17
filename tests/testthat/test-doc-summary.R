test_that("docx summary", {
  example_docx <- system.file(package = "officer", "doc_examples/example.docx")

  doc <- read_docx(path = example_docx)
  doc_data <- docx_summary(doc)
  table_data <- doc_data[!is.na(doc_data$table_index) & doc_data$is_header, ]
  expect_equal(table_data$text, c("Petals", "Internode", "Sepal", "Bract"))

  doc_data_pr <- docx_summary(doc)
  table_data <- doc_data_pr[!is.na(doc_data_pr$table_index), ]
  # the document ends with two empty paragraphs, which have no row
  expect_equal(tail(doc_data_pr, 2)[["text"]], c("Note", "New line note"))

  doc <- read_docx()
  doc <- body_add_fpar(
    x = doc,
    value = fpar(run_word_field(field = "Date \\@ \"MMMM d yyyy\""))
  )
  x <- print(doc, tempfile(fileext = ".docx"))
  doc <- read_docx(x)
  expect_equal(docx_summary(doc)$text, "Date \\@ \"MMMM d yyyy\"")
  doc <- read_docx(x)
  # once its field is removed, the paragraph is empty: no row
  expect_equal(nrow(docx_summary(doc, remove_fields = TRUE)), 0)
})

test_that("complex docx table", {
  doc <- read_docx(path = "docs_dir/table-complex.docx")
  doc_data <- docx_summary(doc)
  table_data <- doc_data[!is.na(doc_data$table_index), ]
  table_data <- table_data[order(table_data$row_id, table_data$cell_id), ]

  first_row <- table_data[table_data$row_id %in% 1, ]

  expect_equal(
    first_row$text,
    c(
      "Column head",
      "column head",
      "column head",
      "column head",
      "x",
      "y"
    )
  )
  expect_equal(as.integer(first_row$col_span), c(1, 1, 1, 3, 1, 1))
  expect_equal(as.integer(first_row$row_span), c(2, 2, 2, 1, 2, 2))
  expect_true(all(
    table_data$text[table_data$col_span < 1 | table_data$row_span < 1] %in%
      NA_character_
  ))
})

test_that("preserves non breaking hyphens", {
  doc <- read_docx()

  make_xml_elt <- function(x, y) {
    sprintf(
      paste0(
        officer:::wp_ns_yes,
        "<w:pPr><w:pStyle w:val=\"Normal\"/></w:pPr><w:r>",
        "<w:t xml:space=\"preserve\">%s</w:t>",
        "<w:noBreakHyphen/>",
        "<w:t xml:space=\"preserve\">%s</w:t>",
        "</w:r></w:p>"
      ),
      x,
      y
    )
  }
  doc <- officer:::body_add_xml(
    x = doc,
    str = make_xml_elt("Inspector", "General")
  )
  doc <- officer:::body_add_xml(
    x = doc,
    str = make_xml_elt("General", "Inspector")
  )
  docx_summary(doc)
  expect_equal(
    docx_summary(doc)[["text"]],
    c("Inspector\u002DGeneral", "General\u002DInspector")
  )
})

test_that("detailed summary", {
  doc <- read_docx()

  fpar_ <- fpar(
    ftext("Formatted ", prop = fp_text(bold = TRUE, color = "red")),
    ftext(
      "paragraph ",
      prop = fp_text(
        shading.color = "blue"
      )
    ),
    ftext(
      "with multiple runs.",
      prop = fp_text(italic = TRUE, font.size = 20, font.family = "Arial")
    )
  )

  doc <- body_add_fpar(doc, fpar_, style = "Normal")

  fpar_ <- fpar(
    "Unformatted ",
    "paragraph ",
    "with multiple runs."
  )

  doc <- body_add_fpar(doc, fpar_, style = "Normal")

  doc <- body_add_par(doc, "Single Run", style = "Normal")

  doc <- body_add_fpar(
    doc,
    fpar(
      "Single formatetd run ",
      fp_t = fp_text(bold = TRUE, color = "red")
    )
  )

  xml_elt <- paste0(
    officer:::wp_ns_yes,
    "<w:pPr><w:pStyle w:val=\"Normal\"/></w:pPr>",
    "<w:r><w:rPr></w:rPr><w:t>NA</w:t></w:r>",
    "<w:r><w:rPr><w:b/><w:i/></w:rPr><w:t>toggle</w:t></w:r>",
    "<w:r><w:rPr><w:b w:val=\"0\"/><w:i w:val=\"0\"/></w:rPr><w:t>0</w:t></w:r>",
    "<w:r><w:rPr><w:b w:val=\"1\"/><w:i w:val=\"1\"/></w:rPr><w:t>1</w:t></w:r>",
    "<w:r><w:rPr><w:b w:val=\"false\"/><w:i w:val=\"false\"/></w:rPr><w:t>false</w:t></w:r>",
    "<w:r><w:rPr><w:b w:val=\"true\"/><w:i w:val=\"true\"/></w:rPr><w:t>true</w:t></w:r>",
    "<w:r><w:rPr><w:b w:val=\"off\"/><w:i w:val=\"off\"/></w:rPr><w:t>off</w:t></w:r>",
    "<w:r><w:rPr><w:b w:val=\"on\"/><w:i w:val=\"on\"/></w:rPr><w:t>on</w:t></w:r>",
    "</w:p>"
  )

  doc <- officer:::body_add_xml(
    x = doc,
    str = xml_elt
  )

  # #662
  xml_elt <- paste0(
    officer:::wp_ns_yes,
    "<w:pPr><w:pStyle w:val=\"Normal\"/></w:pPr>",
    "<w:r><w:rPr><w:u/><w:sz/><w:szCs/><w:color/><w:shd/></w:rPr><w:t>no attributes</w:t></w:r>",
    "<w:r><w:rPr><w:shd w:val=\"clear\"/></w:rPr><w:t>shading wo color and fill</w:t></w:r>",
    "</w:p>"
  )

  doc <- officer:::body_add_xml(
    x = doc,
    str = xml_elt
  )

  doc_sum <- docx_summary(doc, detailed = TRUE)

  expect_true("run_content_text" %in% names(doc_sum))
  expect_equal(nrow(doc_sum), 18L)

  expect_true(is.logical(doc_sum$bold))
  expect_true(is.logical(doc_sum$italic))
  expect_true(is.integer(doc_sum$sz))
  expect_true(is.integer(doc_sum$sz_cs))
  expect_true(is.logical(doc_sum$underline))
  expect_true(is.character(doc_sum$color))
  expect_true(is.character(doc_sum$shading))
  expect_true(is.character(doc_sum$shading_color))
  expect_true(is.character(doc_sum$shading_fill))
})


test_that("pptx summary", {
  example_pptx <- system.file(package = "officer", "doc_examples/example.pptx")
  doc <- read_pptx(path = example_pptx)
  doc_data <- pptx_summary(doc)
  table_data <- subset(
    doc_data,
    content_type %in% "table cell" & row_id == 1 & slide_id == 1
  )
  expect_equal(table_data$text, c("Header 1 ", "Header 2", "Header 3"))

  table_data <- subset(
    doc_data,
    content_type %in% "table cell" & row_id == 4 & slide_id == 1
  )
  expect_equal(table_data$text, c("B", "9.0", "Salut"))

  example_pptx <- "docs_dir/table-complex.pptx"
  doc <- read_pptx(path = example_pptx)
  doc_data <- pptx_summary(doc)
  table_data <- subset(
    doc_data,
    content_type %in% "table cell" & cell_id == 3 & slide_id == 1
  )
  expect_equal(
    table_data$text,
    c(
      "Header 3",
      NA,
      "blah blah blah",
      "Salut",
      "Hello",
      "sisi",
      NA,
      NA,
      NA,
      NA
    )
  )
  expect_equal(table_data$row_span, c(1, 1, 1, 1, 1, 4, 0, 0, 0, 1))
  expect_equal(table_data$col_span, c(1, 0, 1, 1, 1, 1, 1, 1, 1, 0))

  slide2_data <- subset(doc_data, content_type %in% "paragraph" & slide_id == 2)
  expect_equal(slide2_data$text, c("coco", "line of text", "blah blah blah"))

  doc_data_pr <- pptx_summary(doc, preserve = TRUE)
  expect_equal(doc_data_pr[23, ][["text"]], "blah\n \nblah\n \nblah")
})


test_that("empty slide summary", {
  example_pptx <- "docs_dir/test_empty.pptx"
  doc <- read_pptx(path = example_pptx)
  run <- try(pptx_summary(doc), silent = TRUE)
  expect_false(inherits(run, "try-error"))
})

test_that("docx summary exposes para_id for joining with comments", {
  doc <- read_docx(path = "docs_dir/test-docx_comments.docx")
  doc_data <- docx_summary(doc)
  expect_true("para_id" %in% colnames(doc_data))

  doc_data_detailed <- docx_summary(doc, detailed = TRUE)
  expect_true("para_id" %in% colnames(doc_data_detailed))

  comments <- docx_comments(doc)
  single_par_ids <- vapply(
    comments$para_id,
    function(x) if (length(x) > 0) x[[1]] else NA_character_,
    NA_character_
  )
  # comments with an empty commented text have no parent paragraph
  single_par_ids <- single_par_ids[!is.na(single_par_ids)]
  expect_true(all(single_par_ids %in% doc_data$para_id))
})

test_that("docx_summary() does not change the document", {
  # it removed the fields of the document with remove_fields = TRUE, and
  # always left its index attributes in the tree, so in the file written.
  # The file written after a summary must be the one written without it.
  make_doc <- function() {
    doc <- read_docx()
    doc <- body_add_fpar(
      doc,
      fpar(ftext("Page "), run_word_field(field = "PAGE"))
    )
    body_add_table(doc, data.frame(a = 1:2))
  }
  body_xml <- function(doc) {
    path <- print(doc, target = tempfile(fileext = ".docx"))
    as.character(read_docx(path)$doc_obj$get())
  }
  reference <- body_xml(make_doc())
  doc <- make_doc()
  s <- docx_summary(doc, remove_fields = TRUE)
  s_detailed <- docx_summary(doc, detailed = TRUE)
  expect_identical(body_xml(doc), reference)
  expect_length(xml2::xml_find_all(doc$doc_obj$get(), "//w:instrText"), 1L)
  expect_length(xml2::xml_find_all(doc$doc_obj$get(), "//@w:doc_index"), 0L)
})

test_that("docx_summary() reports the links of the document", {
  # the links are found by the index attributes of the copy summarised
  doc <- read_docx()
  doc <- body_add_fpar(
    doc,
    fpar(
      "See ",
      hyperlink_ftext(href = "https://www.r-project.org", text = "R")
    )
  )
  path <- print(doc, target = tempfile(fileext = ".docx"))
  s <- docx_summary(read_docx(path), detailed = TRUE)
  expect_identical(
    s$link[s$run_content_text %in% "R"],
    "https://www.r-project.org"
  )
})

test_that("docx_summary() keeps the order of the document", {
  # paragraphs and table cells were bound paragraphs first: a paragraph
  # after a table came before the cells of the table
  doc <- read_docx()
  doc <- body_add_par(doc, "before")
  doc <- body_add_table(doc, data.frame(a = c("x", "y")))
  doc <- body_add_par(doc, "after")
  for (preserve in c(FALSE, TRUE)) {
    s <- docx_summary(doc, preserve = preserve)
    expect_false(is.unsorted(s$doc_index))
    expect_identical(s$text[c(1, nrow(s))], c("before", "after"))
  }
})

test_that("docx_summary() keeps table cells without runs, not empty paragraphs", {
  # the summary started from the runs: an empty cell as Word writes it (a
  # paragraph without run) was lost. An empty paragraph outside a table has
  # no row: the default template starts with one
  doc <- read_docx()
  doc <- body_add_par(doc, "before")
  doc <- body_add_xml(
    doc,
    paste0(
      "<w:tbl xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">",
      "<w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>",
      "<w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr>",
      "</w:tbl>"
    )
  )
  doc <- body_add_xml(
    doc,
    "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/>"
  )
  doc <- body_add_par(doc, "after")
  s <- docx_summary(doc)
  expect_identical(s$text, c("before", "A", "", "after"))
  expect_identical(
    s$content_type,
    c("paragraph", "table cell", "table cell", "paragraph")
  )
  s <- docx_summary(doc, detailed = TRUE)
  expect_identical(nrow(s), 4L)
  expect_true(is.na(s$run_index[3]))
  # the default template, empty paragraph included
  expect_identical(nrow(docx_summary(read_docx())), 0L)
})

test_that("a table cell covered by a merge has no text, an empty cell has \"\"", {
  doc <- read_docx(path = "docs_dir/table-complex.docx")
  s <- docx_summary(doc)
  cells <- s[!is.na(s$table_index), ]
  covered <- as.integer(cells$col_span) < 1 | as.integer(cells$row_span) < 1
  expect_gt(sum(covered), 0)
  expect_true(all(is.na(cells$text[covered])))
  expect_false(anyNA(cells$text[!covered]))
  expect_gt(sum(cells$text[!covered] %in% ""), 0)
})

test_that("docx_summary() gives col_span and row_span as integers", {
  doc <- read_docx(path = "docs_dir/table-complex.docx")
  for (detailed in c(FALSE, TRUE)) {
    s <- docx_summary(doc, detailed = detailed)
    expect_type(s$col_span, "integer")
    expect_type(s$row_span, "integer")
  }
})

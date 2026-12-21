# print() reads each part once, with the namespace cleanup, and writes it
# without parsing it again; what it adds afterwards is created by name.

part_text <- function(docx, part) {
  dir <- tempfile()
  unpack_folder(docx, dir)
  paste(readLines(file.path(dir, part), warn = FALSE), collapse = "")
}

test_that("a section header written through a context keeps its namespaces (#655)", {
  doc <- read_docx()
  doc <- body_set_default_section(
    doc,
    prop_section(header_default = block_list(fpar("This is some text")))
  )
  z <- body_append_start_context(doc)
  write_elements_to_context(context = z, fpar("a paragraph"))
  doc <- body_append_stop_context(z)
  docx <- print(doc, target = tempfile(fileext = ".docx"))

  dir <- tempfile()
  unpack_folder(docx, dir)
  headers <- list.files(file.path(dir, "word"), pattern = "^header[0-9]+\\.xml$")
  expect_gt(length(headers), 0)
  texts <- vapply(headers, function(h) {
    xml_text(expect_no_warning(read_xml(file.path(dir, "word", h))))
  }, "")
  expect_true(any(grepl("This is some text", texts, fixed = TRUE)))
})

test_that("a final section added by print() declares no namespace", {
  doc <- body_add_par(read_docx(), "no final section")
  body <- xml_find_first(doc$doc_obj$get(), "w:body")
  xml_remove(xml_child(body, xml_length(body)))
  docx <- print(doc, target = tempfile(fileext = ".docx"))
  expect_match(
    part_text(docx, "word/document.xml"),
    "<w:sectPr>\\s*<w:type w:val=\"continuous\"/>\\s*</w:sectPr>"
  )
})

test_that("references copied by copy_header_refs declare no namespace", {
  doc <- read_docx()
  doc <- body_add_par(doc, "before")
  doc <- body_end_block_section(doc, block_section(prop_section(type = "nextPage")))
  doc <- body_add_par(doc, "after")
  doc <- body_set_default_section(doc, prop_section(
    header_default = block_list(fpar("header")),
    footer_default = block_list(fpar("footer"))
  ))
  docx <- print(
    doc,
    target = tempfile(fileext = ".docx"),
    copy_header_refs = TRUE,
    copy_footer_refs = TRUE
  )
  body <- part_text(docx, "word/document.xml")
  refs <- regmatches(body, gregexpr("<w:(header|footer)Reference[^>]*>", body))[[1]]
  # one in the section of the paragraph, one in the default section, each
  expect_length(refs, 4)
  expect_false(any(grepl("xmlns", refs, fixed = TRUE)))
})

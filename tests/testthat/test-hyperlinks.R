href_list <- c(
  "https://github.com/davidgohel",
  "http://www.google.com?a=1&b=2",
  "http://www.google.com/folder1",
  "http://leginfo.legislature.ca.gov/faces/codes_displaySection.xhtml?lawCode=EDC&sectionNum=52164.1",
  "https://spec.tass.ru/avangard-na-shabolovke/?from=newsapp&utm_partner_id=149"
)
block_links <- lapply(href_list, function(link) {
  fpar(hyperlink_ftext(text = "link", href = link))
})
block_links <- do.call(block_list, block_links)

test_that("add hyperlink in docx", {
  x <- read_docx()
  x <- body_add_blocks(x, block_links)
  filename <- print(x, target = tempfile(fileext = ".docx"))

  x <- read_docx(path = filename)
  rel_df <- x$doc_obj$rel_df()
  expect_true(all(href_list %in% rel_df$target))
  subset_rel <- rel_df[rel_df$target %in% href_list, ]
  if (nrow(subset_rel) > 0) {
    expect_true(all(subset_rel$target %in% href_list))
    expect_true(all(subset_rel$target_mode %in% "External"))
    expect_match(subset_rel$type, "^http://schemas(.*)hyperlink$")

    body <- docx_body_xml(x)
    nodes_hyperlink <- xml_find_all(body, "//w:hyperlink")
    expect_length(nodes_hyperlink, 5)
    expect_true(all(xml_attr(nodes_hyperlink, "id") %in% subset_rel$id))
  }
})

test_that("add hyperlink in pptx", {
  x <- read_pptx()
  x <- add_slide(x, "Title and Content")
  x <- ph_with(x, block_links, location = ph_location_type())
  filename <- print(x, target = tempfile(fileext = ".pptx"))

  x <- read_pptx(path = filename)
  slide <- x$slide$get_slide(x$cursor)

  rel_df <- slide$rel_df()
  expect_true(all(href_list %in% rel_df$target))
  subset_rel <- rel_df[rel_df$target %in% href_list, ]
  if (nrow(subset_rel) > 0) {
    expect_true(all(subset_rel$target %in% href_list))
    expect_true(all(subset_rel$target_mode %in% "External"))
    expect_match(subset_rel$type, "^http://schemas(.*)hyperlink$")

    nodes_hlinkclick <- xml_find_all(
      slide$get(),
      "/p:sld/p:cSld/p:spTree/p:sp/p:txBody/a:p/a:r/a:rPr/a:hlinkClick"
    )
    expect_length(nodes_hlinkclick, 5)
    expect_true(all(xml_attr(nodes_hlinkclick, "id") %in% subset_rel$id))
  }
})

test_that("a link to a bookmark names it in docx", {
  x <- read_docx()
  x <- body_add_fpar(x, fpar(hyperlink_ftext(text = "back", href = "#target")))
  x <- body_add_par(x, "Target")
  x <- body_bookmark(x, "target")
  filename <- print(x, target = tempfile(fileext = ".docx"))

  x <- read_docx(path = filename)
  node <- xml_find_first(docx_body_xml(x), "//w:hyperlink")
  expect_equal(xml_attr(node, "anchor"), "target")
  expect_true(is.na(xml_attr(node, "id")))
  expect_false("#target" %in% x$doc_obj$rel_df()$target)
})

test_that("the text of a link is escaped in docx", {
  x <- read_docx()
  x <- body_add_fpar(
    x,
    fpar(hyperlink_ftext(text = "R & D <1>", href = "https://example.org"))
  )
  filename <- print(x, target = tempfile(fileext = ".docx"))
  x <- read_docx(path = filename)
  node <- xml_find_first(docx_body_xml(x), "//w:hyperlink//w:t")
  expect_equal(xml_text(node), "R & D <1>")
})

test_that("html writes the text of a link", {
  link <- hyperlink_ftext(text = "R & D", href = "https://x.org?a=1&b=2")
  expect_equal(
    to_html(link),
    "<a href=\"https://x.org?a=1&amp;b=2\"><span>R &amp; D</span></a>"
  )
})

test_that("a link to a bookmark points at its rtf name", {
  rtf <- to_rtf(hyperlink_ftext(text = "back", href = "#tab-1"))
  expect_match(rtf, paste0("HYPERLINK \"#", rtf_bookmark_name("tab-1"), "\""), fixed = TRUE)
})

test_that("a slide writes the text of a link to a bookmark, and warns", {
  x <- read_pptx()
  x <- add_slide(x, "Title and Content")
  expect_warning(
    x <- ph_with(x, fpar(hyperlink_ftext(text = "back", href = "#target")),
      location = ph_location_type()
    ),
    "link to a bookmark"
  )
  slide <- x$slide$get_slide(x$cursor)$get()
  expect_length(xml_find_all(slide, "//a:hlinkClick"), 0)
  expect_equal(xml_text(xml_find_first(slide, "//a:r/a:t")), "back")
})

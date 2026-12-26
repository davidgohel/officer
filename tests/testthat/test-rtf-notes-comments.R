test_that("a footnote is an RTF footnote, numbered by the word processor", {
  note <- run_footnote(block_list(fpar("The note.")))
  out <- to_rtf(fpar("Text", note))
  expect_match(out, "Text{\\super\\chftn}{\\footnote", fixed = TRUE)
  expect_match(out, "{\\super\\chftn}The note.", fixed = TRUE)
  expect_no_match(out, "list(", fixed = TRUE)
})

test_that("an RTF document numbers its footnotes in arabic figures", {
  path <- print(rtf_add(rtf_doc(), fpar("x")), target = tempfile(fileext = ".rtf"))
  expect_match(paste(readLines(path), collapse = ""), "\\ftnbj\\ftnnar", fixed = TRUE)
})

test_that("a comment is an RTF annotation on its range", {
  com <- run_comment(
    block_list(fpar("A remark.")),
    run = ftext("commented"),
    author = "Author",
    date = "2026-12-26 14:30",
    initials = "AU"
  )
  out <- to_rtf(fpar("Some ", com))
  id <- regmatches(out, regexpr("(?<=atrfstart )[a-zA-Z0-9]+", out, perl = TRUE))
  expect_match(out, paste0("{\\*\\atrfstart ", id, "}commented{\\*\\atrfend ", id, "}"), fixed = TRUE)
  expect_match(out, "{\\*\\atnid AU}{\\*\\atnauthor Author}", fixed = TRUE)
  expect_match(out, "{\\*\\atntime \\yr2026\\mo12\\dy26\\hr14\\min30}\\chatn", fixed = TRUE)
  expect_match(out, paste0("{\\*\\annotation{\\*\\atnref ", id, "}"), fixed = TRUE)
  expect_match(out, "A remark.", fixed = TRUE)
  expect_no_match(out, "list(", fixed = TRUE)
})

test_that("a comment without a date has no time stamp", {
  out <- to_rtf(fpar(run_comment("A remark.", run = ftext("x"))))
  expect_no_match(out, "atntime", fixed = TRUE)
  expect_match(out, "A remark.", fixed = TRUE)
})

test_that("a styled text keeps its text in RTF and says its style is lost", {
  expect_warning(
    out <- to_rtf(fpar(run_wordtext("styled", "Strong"))),
    class = "officer_left_out"
  )
  expect_match(out, "styled\\par}", fixed = TRUE)
  expect_no_match(out, "Strong", fixed = TRUE)
})

test_that("html writes a comment as a title and a styled text as its text", {
  com <- run_comment("A \"remark\".", run = ftext("commented"), author = "Author")
  out <- to_html(fpar(com, run_wordtext("styled", "Strong")))
  expect_match(out, "<span title=\"Author: A &quot;remark&quot;.\">", fixed = TRUE)
  expect_match(out, ">commented</span>", fixed = TRUE)
  expect_match(out, "<span>styled</span>", fixed = TRUE)
})

test_that("html leaves a footnote out and says so", {
  expect_warning(
    out <- to_html(fpar("Text", run_footnote(block_list(fpar("The note."))))),
    class = "officer_left_out"
  )
  expect_no_match(out, "The note.", fixed = TRUE)
})

test_that("footnote marks take their format from a footnote reference style", {
  blue <- fp_text_lite(color = "blue", font.size = 9, vertical.align = "superscript")
  doc <- rtf_add(rtf_doc(), fpar(
    "Text",
    run_footnote(block_list(fpar("One.")), prop = blue),
    run_footnote(block_list(fpar("Two.")), prop = blue)
  ))
  out <- paste(readLines(print(doc, target = tempfile(fileext = ".rtf"))), collapse = "")
  style <- regmatches(out, regexpr("\\{\\\\\\*\\\\cs[0-9]+\\\\additive [^}]*footnote reference;\\}", out))
  expect_length(style, 1L)
  cs <- regmatches(style, regexpr("\\\\cs[0-9]+", style))
  expect_equal(lengths(regmatches(out, gregexpr(paste0("{", cs, " "), out, fixed = TRUE))), 4L)
})

test_that("footnote marks of different formats are said to take the first", {
  blue <- fp_text_lite(color = "blue", vertical.align = "superscript")
  doc <- rtf_add(rtf_doc(), fpar(
    "Text",
    run_footnote(block_list(fpar("One.")), prop = blue),
    run_footnote(block_list(fpar("Two.")))
  ))
  expect_warning(
    print(doc, target = tempfile(fileext = ".rtf")),
    "format of footnote marks"
  )
})

test_that("a document without footnote declares no footnote reference style", {
  out <- paste(readLines(print(rtf_add(rtf_doc(), fpar("x")), target = tempfile(fileext = ".rtf"))), collapse = "")
  expect_no_match(out, "footnote reference", fixed = TRUE)
})

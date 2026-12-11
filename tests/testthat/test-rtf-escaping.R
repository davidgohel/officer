test_that("str_encode_to_rtf escapes the three characters that are RTF syntax", {
  # a backslash starts a control word, a brace opens or closes a group
  expect_equal(str_encode_to_rtf("a\\b"), "a\\\\b")
  expect_equal(str_encode_to_rtf("a{b"), "a\\{b")
  expect_equal(str_encode_to_rtf("a}b"), "a\\}b")
  expect_equal(str_encode_to_rtf("{}\\"), "\\{\\}\\\\")
  expect_equal(
    str_encode_to_rtf("chemin C:\\Users\\x"),
    "chemin C:\\\\Users\\\\x"
  )
})

test_that("str_encode_to_rtf still encodes what is not ASCII", {
  expect_equal(str_encode_to_rtf("ete"), "ete")
  expect_equal(str_encode_to_rtf("\u00e9"), "\\uc1\\u233?")
  # and the two can meet in the same string
  expect_equal(str_encode_to_rtf("{\u00e9}"), "\\{\\uc1\\u233?\\}")
})

test_that("str_encode_to_rtf is vectorised and keeps empty strings", {
  expect_equal(str_encode_to_rtf(c("a{b", "c}d")), c("a\\{b", "c\\}d"))
  expect_equal(str_encode_to_rtf(""), "")
})

test_that("a text holding braces does not break the document", {
  # the braces of a document are its structure: an unescaped `{` in a text
  # opens a group that is never closed, and the file cannot be read at all.
  # Counting them is how that is caught without opening the file in Word.
  path <- tempfile(fileext = ".rtf")
  doc <- rtf_doc()
  doc <- rtf_add(doc, fpar("une accolade ouvrante { seule"))
  doc <- rtf_add(doc, fpar("une accolade fermante } seule"))
  doc <- rtf_add(doc, fpar("un antislash C:\\Users\\x"))
  doc <- rtf_add(doc, fpar("le dernier paragraphe"))
  print(doc, target = path)

  content <- paste(readLines(path, warn = FALSE), collapse = "")
  chars <- strsplit(content, "")[[1]]
  escaped <- c(FALSE, chars[-length(chars)] == "\\")
  opening <- sum(chars == "{" & !escaped)
  closing <- sum(chars == "}" & !escaped)
  expect_equal(opening, closing)

  # and the text itself is there, escaped
  expect_true(grepl("accolade ouvrante \\{ seule", content, fixed = TRUE))
  expect_true(grepl("accolade fermante \\} seule", content, fixed = TRUE))
  expect_true(grepl("C:\\\\Users\\\\x", content, fixed = TRUE))
  # the paragraph after the braces survived
  expect_true(grepl("le dernier paragraphe", content, fixed = TRUE))
})

test_that("the text of a table cell is escaped too", {
  skip_if_not_installed("flextable")
  path <- tempfile(fileext = ".rtf")
  dat <- data.frame(
    code = c("AE-001", "AE-002"),
    libelle = c("chemin C:\\Users\\x", "formule {R}"),
    stringsAsFactors = FALSE
  )
  doc <- rtf_doc()
  doc <- rtf_add(doc, flextable::flextable(dat))
  doc <- rtf_add(doc, fpar("apres le tableau"))
  print(doc, target = path)

  content <- paste(readLines(path, warn = FALSE), collapse = "")
  chars <- strsplit(content, "")[[1]]
  escaped <- c(FALSE, chars[-length(chars)] == "\\")
  expect_equal(sum(chars == "{" & !escaped), sum(chars == "}" & !escaped))
  expect_true(grepl("formule \\{R\\}", content, fixed = TRUE))
  expect_true(grepl("C:\\\\Users\\\\x", content, fixed = TRUE))
  expect_true(grepl("apres le tableau", content, fixed = TRUE))
})

sheet_xml <- function(x, part = "xl/worksheets/sheet1.xml") {
  f <- print(x, target = tempfile(fileext = ".xlsx"))
  d <- tempfile()
  unpack_folder(f, d)
  paste(readLines(file.path(d, part), warn = FALSE), collapse = "")
}

test_that("a rich text cell takes the format of a fp_cell", {
  x <- read_xlsx()
  cell <- fp_cell(
    background.color = "yellow",
    border.bottom = fp_border(width = 2.25, color = "red"),
    border.top = fp_border(width = 0.75),
    border.left = fp_border(width = 1.5, style = "dashed"),
    vertical.align = "top",
    text.direction = "btlr"
  )
  par <- fpar("centred", fp_p = fp_par(text.align = "center"))
  x <- sheet_write_data(x, par, sheet = "Feuil1", fp_c = cell)
  xml <- sheet_xml(x)
  s <- as.integer(sub('.*<c r="A1" s="([0-9]+)".*', "\\1", xml))
  styles <- sheet_xml(x, "xl/styles.xml")
  xfs <- regmatches(
    styles,
    gregexpr("<xf [^>]*>(<alignment[^>]*/>)?", styles)
  )[[1]]
  cell_xfs <- xfs[-seq_len(length(gregexpr("<cellStyleXfs", styles)[[1]]))]
  expect_match(styles, 'style="thick">\\s*<color rgb="FFFF0000"/>')
  expect_match(styles, 'style="thin">', fixed = TRUE)
  expect_match(styles, 'style="mediumDashed">', fixed = TRUE)
  expect_match(styles, 'rgb="FFFFFF00"', fixed = TRUE)
  expect_match(
    styles,
    'horizontal="center" vertical="top" textRotation="90" wrapText="1"',
    fixed = TRUE
  )
  expect_true(s > 0)
})

test_that("a fp_c that is not a fp_cell is refused", {
  expect_error(
    sheet_write_data(read_xlsx(), fpar("a"), sheet = "Feuil1", fp_c = "red"),
    "Expected <fp_cell>"
  )
})

test_that("cells are merged, the mergeCells element at its place", {
  x <- sheet_write_data(read_xlsx(), "title", sheet = "Feuil1")
  x <- sheet_merge_cells(x, sheet = "Feuil1", ref = "A1:C1")
  x <- sheet_merge_cells(x, sheet = "Feuil1", ref = "A2:A3")
  xml <- sheet_xml(x)
  expect_match(
    xml,
    '<mergeCells count="2">\\s*<mergeCell ref="A1:C1"/>\\s*<mergeCell ref="A2:A3"/>\\s*</mergeCells>'
  )
  # after sheetData, before pageMargins
  expect_true(regexpr("</sheetData>", xml) < regexpr("<mergeCells", xml))
  expect_true(regexpr("<mergeCells", xml) < regexpr("<pageMargins", xml))
  expect_error(
    sheet_merge_cells(x, "Feuil1", ref = "A1"),
    "is not a range of cells"
  )
})

test_that("a line break and an alignment show without fp_c", {
  x <- sheet_write_data(
    read_xlsx(),
    fpar("centred", fp_p = fp_par(text.align = "center")),
    sheet = "Feuil1"
  )
  x <- sheet_write_data(x, c("a\nb", "c"), sheet = "Feuil1", start_row = 2)
  x <- sheet_write_data(
    x,
    fpar(ftext("before"), run_linebreak(), ftext("after")),
    sheet = "Feuil1",
    start_row = 4
  )
  x <- sheet_write_data(
    x,
    block_list(fpar(ftext("one"), run_linebreak(), ftext("two"))),
    sheet = "Feuil1",
    start_row = 5
  )
  x <- sheet_write_data(
    x,
    data.frame(v = c("x\ny", "z")),
    sheet = "Feuil1",
    start_row = 6
  )
  x <- sheet_write_data(x, fpar("plain"), sheet = "Feuil1", start_row = 9)
  xml <- sheet_xml(x)
  styles <- sheet_xml(x, "xl/styles.xml")
  s_of <- function(ref) {
    m <- regmatches(xml, regexpr(sprintf('<c r="%s"( s="[0-9]+")?', ref), xml))
    sub('.* s="([0-9]+)"', "\\1", if (grepl(" s=", m)) m else NA)
  }
  xfs <- regmatches(
    styles,
    gregexpr("<xf [^>]*>(\\s*<alignment[^>]*/>)?", styles)
  )[[1]]
  xfs <- xfs[-seq_len(length(gregexpr("<cellStyleXfs", styles)[[1]]))]
  xf <- function(ref) xfs[as.integer(s_of(ref)) + 1L]
  expect_match(xf("A1"), 'horizontal="center"', fixed = TRUE)
  for (ref in c("A2", "A4", "A5", "A7")) {
    expect_match(xf(ref), 'wrapText="1"', fixed = TRUE)
  }
  # a text that says nothing more gets no format
  for (ref in c("A3", "A6", "A8", "A9")) {
    expect_true(is.na(s_of(ref)))
  }
})

test_that("the cells of a merge take the style of its first cell", {
  x <- sheet_write_data(
    read_xlsx(),
    fpar("title"),
    sheet = "Feuil1",
    start_row = 2,
    fp_c = fp_cell(border = fp_border(width = 1.5))
  )
  x <- sheet_write_data(
    x,
    "own",
    sheet = "Feuil1",
    start_row = 3,
    start_col = 2
  )
  x <- sheet_merge_cells(x, sheet = "Feuil1", ref = "A2:C3")
  xml <- sheet_xml(x)
  s <- sub('.*<c r="A2" (s="[0-9]+").*', "\\1", xml)
  # the cells not written take it, so that the border runs along the merge
  for (ref in c("B2", "C2", "A3", "C3")) {
    expect_match(xml, sprintf('<c r="%s" %s/>', ref, s), fixed = TRUE)
  }
  # a cell written in the range keeps its own style
  expect_match(xml, '<c r="B3" t="inlineStr">', fixed = TRUE)
  # no style on the first cell, nothing added
  x <- sheet_write_data(read_xlsx(), "plain", sheet = "Feuil1")
  x <- sheet_merge_cells(x, sheet = "Feuil1", ref = "A1:B1")
  expect_false(grepl('<c r="B1"', sheet_xml(x), fixed = TRUE))
})

test_that("widths are set, in order, and no empty cols is written", {
  x <- read_xlsx()
  expect_false(grepl("<cols", sheet_xml(x), fixed = TRUE))
  x <- sheet_set_widths(x, sheet = "Feuil1", cols = c(3, 1), widths = c(2, 1))
  x <- sheet_set_widths(x, sheet = "Feuil1", cols = 3, widths = 1)
  xml <- sheet_xml(x)
  expect_match(
    xml,
    '<cols>\\s*<col min="1" max="1" width="12" customWidth="1"/>\\s*<col min="3" max="3" width="12" customWidth="1"/>\\s*</cols>'
  )
  expect_true(regexpr("<sheetFormatPr", xml) < regexpr("<cols>", xml))
  expect_true(regexpr("<cols>", xml) < regexpr("<sheetData", xml))
})

test_that("heights are set, and replace the one of a row read back", {
  x <- sheet_write_data(read_xlsx(), c("a", "b"), sheet = "Feuil1")
  x <- sheet_set_heights(x, sheet = "Feuil1", rows = 2:3, heights = 0.5)
  f <- print(x, target = tempfile(fileext = ".xlsx"))
  xml <- sheet_xml(x)
  expect_match(xml, '<row r="2" ht="36" customHeight="1">', fixed = TRUE)
  expect_match(xml, '<row r="3" ht="36" customHeight="1"/>', fixed = TRUE)
  y <- read_xlsx(f)
  y <- sheet_set_heights(y, sheet = "Feuil1", rows = 2, heights = 0.25)
  expect_match(
    sheet_xml(y),
    '<row r="2" ht="18" customHeight="1">',
    fixed = TRUE
  )
})

test_that("a sheet with heights and no cell is written", {
  x <- sheet_set_heights(read_xlsx(), sheet = "Feuil1", rows = 1, heights = 0.5)
  expect_match(
    sheet_xml(x),
    '<sheetData><row r="1" ht="36" customHeight="1"/></sheetData>',
    fixed = TRUE
  )
})

test_that("widths are read back as they were set", {
  x <- read_xlsx()
  expect_identical(sheet_get_widths(x, "Feuil1", 1:2), c(NA_real_, NA_real_))
  x <- sheet_set_widths(x, sheet = "Feuil1", cols = c(1, 3), widths = c(2, 1))
  got <- sheet_get_widths(x, "Feuil1", 1:3)
  expect_equal(got, c(2, NA, 1), tolerance = 1e-3)
  expect_equal(
    sheet_get_widths(x, "Feuil1", 1, unit = "cm"),
    5.08,
    tolerance = 1e-3
  )
  # a range read from a workbook made elsewhere
  y <- read_xlsx()
  cols <- officer:::worksheet_child(
    officer:::sheet_object(y, "Feuil1")$get(),
    "cols"
  )
  officer:::ssml_add_child(
    cols,
    "col",
    min = "2",
    max = "4",
    width = "12",
    customWidth = "1"
  )
  expect_equal(
    sheet_get_widths(y, "Feuil1", 1:5),
    c(NA, 1, 1, 1, NA),
    tolerance = 1e-3
  )
})

test_that("a width is in digits of the Normal font of the workbook", {
  # the template: Calibri 12, a digit of 8 pixels at 96 to the inch, so
  # 12 digits to the inch (measured in Excel: 1, 2 and 3 inches exactly)
  x <- read_xlsx()
  expect_identical(officer:::xlsx_digit_pixels(x$styles), 8)
  x <- sheet_set_widths(x, sheet = "Feuil1", cols = 1:3, widths = 1:3)
  expect_match(
    sheet_xml(x),
    '<col min="2" max="2" width="24" customWidth="1"/>',
    fixed = TRUE
  )
  # Calibri 11, Excel's own default: 7 pixels
  d <- tempfile()
  unpack_folder(
    system.file("template", "template.xlsx", package = "officer"),
    d
  )
  st <- file.path(d, "xl", "styles.xml")
  writeLines(
    sub(
      '<sz val="12"/>',
      '<sz val="11"/>',
      readLines(st, warn = FALSE),
      fixed = TRUE
    ),
    st
  )
  f <- tempfile(fileext = ".xlsx")
  pack_folder(d, f)
  expect_identical(officer:::xlsx_digit_pixels(read_xlsx(f)$styles), 7)
})

test_that("an infinity is left out, with a warning", {
  x <- read_xlsx()
  sheet <- sheet_names(x)[1]
  expect_warning(
    x <- sheet_write_data(
      x,
      data.frame(v = c(1, Inf, -Inf, NaN)),
      sheet = sheet
    ),
    "2 infinite values left out"
  )
  out <- tempfile(fileext = ".xlsx")
  print(x, target = out)
  dir <- tempfile()
  unpack_folder(out, dir)
  xml <- paste(
    readLines(file.path(dir, "xl", "worksheets", "sheet1.xml"), warn = FALSE),
    collapse = ""
  )
  expect_false(grepl("Inf", xml, fixed = TRUE))
  expect_match(xml, "<c r=\"A3\"/>", fixed = TRUE)
  expect_match(xml, "<c r=\"A4\"/>", fixed = TRUE)
  expect_no_warning(sheet_write_data(
    read_xlsx(),
    data.frame(v = 1:2),
    sheet = sheet
  ))
})

test_that("a cell format already in the workbook is found again", {
  x <- read_xlsx()
  # the default format of the template is the first one, index 0
  expect_equal(x$styles$get_style_id(), 0L)
  a <- x$styles$get_style_id(num_fmt_id = 14L, halign = NA, valign = NA)
  b <- x$styles$get_style_id(num_fmt_id = 14L, halign = NULL, valign = "")
  expect_equal(a, b)
})

test_that("setting a column inside a range cuts the range around it", {
  x <- read_xlsx()
  sheet <- sheet_names(x)[1]
  cols <- officer:::worksheet_child(
    officer:::sheet_object(x, sheet)$get(),
    "cols"
  )
  officer:::ssml_add_child(
    cols,
    "col",
    min = "1",
    max = "5",
    width = "20",
    customWidth = "1"
  )
  x <- sheet_set_widths(x, sheet = sheet, cols = 3, widths = 2)
  nodes <- xml2::xml_find_all(
    officer:::sheet_object(x, sheet)$get(),
    "d1:cols/d1:col",
    ns = officer:::ssml_ns
  )
  expect_equal(xml2::xml_attr(nodes, "min"), c("1", "3", "4"))
  expect_equal(xml2::xml_attr(nodes, "max"), c("2", "3", "5"))
  expect_equal(xml2::xml_attr(nodes, "width")[c(1, 3)], c("20", "20"))
  w <- sheet_get_widths(x, sheet = sheet, cols = 1:5)
  expect_equal(w[3], 2, tolerance = 0.01)
  expect_equal(w[1], w[5])
})

test_that("a merge that overlaps another one is refused", {
  x <- read_xlsx()
  sheet <- sheet_names(x)[1]
  x <- sheet_merge_cells(x, sheet = sheet, ref = "A1:B2")
  expect_error(sheet_merge_cells(x, sheet = sheet, ref = "B2:C3"), "overlaps")
  expect_error(sheet_merge_cells(x, sheet = sheet, ref = "A1:B1"), "overlaps")
  x <- sheet_merge_cells(x, sheet = sheet, ref = "C1:D2")
  x <- sheet_merge_cells(x, sheet = sheet, ref = "A3:D3")
  refs <- xml2::xml_attr(
    xml2::xml_find_all(
      officer:::sheet_object(x, sheet)$get(),
      "d1:mergeCells/d1:mergeCell",
      ns = officer:::ssml_ns
    ),
    "ref"
  )
  expect_equal(refs, c("A1:B2", "C1:D2", "A3:D3"))
})

test_that("the spaces that start or end a text are kept", {
  x <- read_xlsx()
  sheet <- sheet_names(x)[1]
  d <- data.frame(a = "  text  ")
  names(d) <- "  name"
  x <- sheet_write_data(x, d, sheet = sheet)
  out <- tempfile(fileext = ".xlsx")
  print(x, target = out)
  dir <- tempfile()
  unpack_folder(out, dir)
  xml <- paste(
    readLines(file.path(dir, "xl", "worksheets", "sheet1.xml"), warn = FALSE),
    collapse = ""
  )
  expect_match(xml, "<t xml:space=\"preserve\">  name</t>", fixed = TRUE)
  expect_match(xml, "<t xml:space=\"preserve\">  text  </t>", fixed = TRUE)
})

test_that("a date-time is written in the time zone of its column", {
  shown <- function(tz) {
    x <- read_xlsx()
    sheet <- sheet_names(x)[1]
    t <- as.POSIXct("2026-07-02 10:30:15", tz = tz)
    x <- sheet_write_data(x, data.frame(t = t), sheet = sheet)
    out <- tempfile(fileext = ".xlsx")
    print(x, target = out)
    dir <- tempfile()
    unpack_folder(out, dir)
    xml <- paste(
      readLines(file.path(dir, "xl", "worksheets", "sheet1.xml"), warn = FALSE),
      collapse = ""
    )
    cell <- regmatches(
      xml,
      regexpr("<c r=\"A2\"[^>]*>.*?</c>", xml, perl = TRUE)
    )
    v <- as.numeric(sub(".*<v>([^<]+)</v>.*", "\\1", cell))
    format(
      as.POSIXct(round((v - 25569) * 86400), origin = "1970-01-01", tz = "UTC"),
      "%Y-%m-%d %H:%M:%S"
    )
  }
  expect_equal(shown("UTC"), "2026-07-02 10:30:15")
  expect_equal(shown("Europe/Paris"), "2026-07-02 10:30:15")
  expect_equal(shown("America/New_York"), "2026-07-02 10:30:15")
})

test_that("a start that is not a cell of a sheet is refused", {
  x <- read_xlsx()
  sheet <- sheet_names(x)[1]
  for (bad in list(0, NA, c(1, 2), "two", 1.5)) {
    expect_error(
      sheet_write_data(x, "a", sheet = sheet, start_row = bad),
      "start_row"
    )
    expect_error(
      sheet_write_data(x, "a", sheet = sheet, start_col = bad),
      "start_col"
    )
  }
  expect_error(
    sheet_write_data(x, c("a", "b"), sheet = sheet, start_row = 1048576),
    "do not fit"
  )
  expect_error(
    sheet_write_data(
      x,
      data.frame(a = 1, b = 2),
      sheet = sheet,
      start_col = 16384
    ),
    "do not fit"
  )
  expect_silent(sheet_write_data(
    x,
    "a",
    sheet = sheet,
    start_row = 1048576,
    start_col = 16384
  ))
})

test_that("a text a cell cannot hold is cleaned, with a warning", {
  x <- read_xlsx()
  sheet <- sheet_names(x)[1]
  expect_warning(
    x <- sheet_write_data(x, "a\x01b", sheet = sheet),
    "control characters"
  )
  expect_warning(
    x <- sheet_write_data(x, strrep("z", 40000), sheet = sheet, start_row = 2),
    "cut to 32767"
  )
  expect_warning(
    x <- sheet_write_data(
      x,
      fpar(ftext("c\x02d")),
      sheet = sheet,
      start_row = 3
    ),
    "control characters"
  )
  out <- tempfile(fileext = ".xlsx")
  print(x, target = out)
  dir <- tempfile()
  unpack_folder(out, dir)
  path <- file.path(dir, "xl", "worksheets", "sheet1.xml")
  expect_no_error(xml2::read_xml(path))
  xml <- paste(readLines(path, warn = FALSE), collapse = "")
  expect_match(xml, ">ab<", fixed = TRUE)
  expect_match(xml, ">cd<", fixed = TRUE)
})

test_that("sheet names and merge ranges are checked as Excel wants them", {
  x <- read_xlsx()
  expect_error(add_sheet(x, ""), "cannot be empty")
  expect_error(add_sheet(x, strrep("a", 32)), "31 at most")
  expect_error(add_sheet(x, "a/b"), "holds")
  expect_error(add_sheet(x, "'q"), "single quote")
  expect_error(add_sheet(x, NA_character_), "cannot be `NA`")
  x <- sheet_merge_cells(x, sheet = sheet_names(x)[1], ref = "a1:b1")
  refs <- xml2::xml_attr(
    xml2::xml_find_all(
      officer:::sheet_object(x, sheet_names(x)[1])$get(),
      "d1:mergeCells/d1:mergeCell",
      ns = officer:::ssml_ns
    ),
    "ref"
  )
  expect_equal(refs, "A1:B1")
  expect_error(sheet_select(list(), "Feuil1"), "rxlsx")
})

test_that("a sheet name is taken without case, and History is refused", {
  x <- read_xlsx()
  first <- sheet_names(x)[1]
  expect_error(add_sheet(x, toupper(first)), "without case")
  expect_error(add_sheet(x, first), "already exists")
  expect_error(add_sheet(x, "History"), "keeps the name")
  expect_error(add_sheet(x, "history"), "keeps the name")
  x <- add_sheet(x, "Histories")
  expect_true("Histories" %in% sheet_names(x))
})

test_that("a chunk a cell cannot hold is left out, with one warning", {
  img <- file.path(R.home("doc"), "html", "logo.jpg")
  x <- read_xlsx()
  sheet <- sheet_names(x)[1]
  par <- fpar(
    "a",
    run_linebreak(),
    "b",
    run_tab(),
    "c",
    run_bookmark("mark", ftext("kept")),
    hyperlink_ftext("site", href = "https://example.org"),
    external_img(img, width = 0.2, height = 0.2),
    run_word_field("PAGE")
  )
  w <- character(0)
  x <- withCallingHandlers(
    sheet_write_data(x, par, sheet = sheet),
    warning = function(cnd) {
      w <<- c(w, conditionMessage(cnd))
      invokeRestart("muffleWarning")
    }
  )
  expect_length(w, 1)
  expect_match(w, "bookmark name (1)", fixed = TRUE)
  expect_match(w, "link (1)", fixed = TRUE)
  expect_match(w, "image (1)", fixed = TRUE)
  expect_match(w, "field (1)", fixed = TRUE)
  out <- tempfile(fileext = ".xlsx")
  print(x, target = out)
  dir <- tempfile()
  unpack_folder(out, dir)
  xml <- rawToChar(readBin(
    file.path(dir, "xl", "worksheets", "sheet1.xml"),
    "raw",
    1e6
  ))
  texts <- gsub(
    "<[^>]+>",
    "",
    regmatches(xml, gregexpr("<t[^>]*>[^<]*</t>", xml))[[1]]
  )
  expect_equal(paste(texts, collapse = ""), "a\nb\tckeptsite")
  expect_no_warning(sheet_write_data(
    read_xlsx(),
    fpar("only text"),
    sheet = sheet
  ))
})

test_that("the layout functions refuse what Excel does not take", {
  x <- read_xlsx()
  sheet <- sheet_names(x)[1]
  for (bad in list(0, 20000, NA, 1.5)) {
    expect_error(sheet_set_widths(x, sheet, cols = bad, widths = 1), "cols")
    expect_error(sheet_get_widths(x, sheet, cols = bad), "cols")
  }
  expect_error(sheet_set_widths(x, sheet, cols = 1, widths = -1), "positive")
  expect_error(sheet_set_widths(x, sheet, cols = 1, widths = NA), "positive")
  expect_error(sheet_set_widths(x, sheet, cols = 1, widths = 100), "more than")
  expect_error(sheet_set_heights(x, sheet, rows = 0, heights = 1), "rows")
  expect_error(sheet_set_heights(x, sheet, rows = 1, heights = -1), "positive")
  expect_error(sheet_set_heights(x, sheet, rows = 1, heights = 10), "more than")
  expect_silent(sheet_set_heights(x, sheet, rows = 1, heights = 409 / 72))
  expect_error(sheet_merge_cells(x, sheet, "A1:A1"), "single cell")
  expect_error(sheet_merge_cells(x, sheet, "A1:ZZZZ1"), "beyond the last cell")
})

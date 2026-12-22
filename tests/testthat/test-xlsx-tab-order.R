# A workbook whose tabs were moved in Excel: the order of the tabs is no
# longer the order of the files. "B", added second, is sheet2.xml, and its
# tab comes first.
reordered_workbook <- function() {
  x <- add_sheet(read_xlsx(), "B")
  first <- sheet_names(x)[1]
  f <- tempfile(fileext = ".xlsx")
  print(x, target = f)
  dir <- tempfile()
  unpack_folder(f, dir)
  wb <- file.path(dir, "xl", "workbook.xml")
  doc <- xml2::read_xml(wb)
  sheets <- xml2::xml_find_all(doc, "//*[local-name()='sheet']")
  xml2::xml_add_sibling(sheets[[1]], sheets[[2]], .where = "before")
  xml2::xml_remove(sheets[[2]])
  xml2::write_xml(doc, wb)
  out <- tempfile(fileext = ".xlsx")
  pack_folder(dir, out)
  list(path = out, first = first)
}

sheet_file_text <- function(path, file) {
  dir <- tempfile()
  unpack_folder(path, dir)
  paste(
    readLines(file.path(dir, "xl", "worksheets", file), warn = FALSE),
    collapse = ""
  )
}

test_that("a sheet is found by its tab, not by the number of its file", {
  wb <- reordered_workbook()
  x <- read_xlsx(wb$path)
  expect_equal(sheet_names(x), c("B", wb$first))
  x <- sheet_write_data(x, "written in B", sheet = "B")
  x <- sheet_write_data(x, "written in the first sheet", sheet = wb$first)
  out <- tempfile(fileext = ".xlsx")
  print(x, target = out)
  expect_match(sheet_file_text(out, "sheet2.xml"), "written in B", fixed = TRUE)
  expect_match(
    sheet_file_text(out, "sheet1.xml"),
    "written in the first sheet",
    fixed = TRUE
  )
  expect_false(grepl(
    "written in B",
    sheet_file_text(out, "sheet1.xml"),
    fixed = TRUE
  ))
})

test_that("removing a sheet removes its own file", {
  wb <- reordered_workbook()
  x <- read_xlsx(wb$path)
  x <- sheet_remove(x, wb$first)
  expect_equal(sheet_names(x), "B")
  files <- list.files(
    file.path(x$package_dir, "xl", "worksheets"),
    pattern = "xml$"
  )
  expect_equal(files, "sheet2.xml")
  x <- sheet_write_data(x, "still B", sheet = "B")
  out <- tempfile(fileext = ".xlsx")
  print(x, target = out)
  expect_match(sheet_file_text(out, "sheet2.xml"), "still B", fixed = TRUE)
})

test_that("a drawing goes to the sheet of its tab", {
  wb <- reordered_workbook()
  x <- read_xlsx(wb$path)
  img <- file.path(R.home("doc"), "html", "logo.jpg")
  x <- sheet_add_drawing(
    x,
    external_img(img, width = 1, height = 1),
    sheet = "B"
  )
  out <- tempfile(fileext = ".xlsx")
  print(x, target = out)
  dir <- tempfile()
  unpack_folder(out, dir)
  rels_dir <- file.path(dir, "xl", "worksheets", "_rels")
  with_drawing <- Filter(
    function(r) {
      grepl(
        "drawing",
        paste(readLines(file.path(rels_dir, r), warn = FALSE), collapse = "")
      )
    },
    list.files(rels_dir)
  )
  expect_equal(with_drawing, "sheet2.xml.rels")
})

test_that("adding a sheet keeps the attributes of the sheets already there", {
  x <- add_sheet(read_xlsx(), "B")
  f <- tempfile(fileext = ".xlsx")
  print(x, target = f)
  dir <- tempfile()
  unpack_folder(f, dir)
  wb <- file.path(dir, "xl", "workbook.xml")
  w <- paste(readLines(wb, warn = FALSE), collapse = "")
  writeLines(sub('name="B"', 'name="B" state="hidden"', w, fixed = TRUE), wb)
  g <- tempfile(fileext = ".xlsx")
  pack_folder(dir, g)
  y <- add_sheet(read_xlsx(g), "a&b<c>")
  h <- tempfile(fileext = ".xlsx")
  print(y, target = h)
  dir2 <- tempfile()
  unpack_folder(h, dir2)
  doc <- xml2::read_xml(file.path(dir2, "xl", "workbook.xml"))
  sheets <- xml2::xml_find_all(doc, "//*[local-name()='sheet']")
  expect_equal(
    xml2::xml_attr(sheets, "name"),
    c(sheet_names(read_xlsx())[1], "B", "a&b<c>")
  )
  expect_equal(xml2::xml_attr(sheets[[2]], "state"), "hidden")
  expect_false(grepl(
    "presentationml",
    paste(
      readLines(file.path(dir2, "xl", "workbook.xml"), warn = FALSE),
      collapse = ""
    )
  ))
})

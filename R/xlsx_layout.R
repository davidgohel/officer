# The layout of a sheet: the order of its children, merged cells, column
# widths and row heights.

# The children of a worksheet, in the order the schema imposes.
worksheet_children_order <- c(
  "sheetPr",
  "dimension",
  "sheetViews",
  "sheetFormatPr",
  "cols",
  "sheetData",
  "sheetCalcPr",
  "sheetProtection",
  "protectedRanges",
  "scenarios",
  "autoFilter",
  "sortState",
  "dataConsolidate",
  "customSheetViews",
  "mergeCells",
  "phoneticPr",
  "conditionalFormatting",
  "dataValidations",
  "hyperlinks",
  "printOptions",
  "pageMargins",
  "pageSetup",
  "headerFooter",
  "rowBreaks",
  "colBreaks",
  "customProperties",
  "cellWatches",
  "ignoredErrors",
  "smartTags",
  "drawing",
  "legacyDrawing",
  "legacyDrawingHF",
  "drawingHF",
  "picture",
  "oleObjects",
  "controls",
  "webPublishItems",
  "tableParts",
  "extLst"
)

# A SpreadsheetML node created by name. Without a prefix, xml2 gives it no
# namespace, and XPath would not find it again before the sheet is parsed
# anew: the default namespace is set on it.
#' @importFrom xml2 xml_set_namespace xml_add_sibling
ssml_add_child <- function(parent, name, ...) {
  node <- xml_add_child(parent, name, ...)
  xml_set_namespace(node, uri = ssml_uri)
  node
}
ssml_add_sibling <- function(sibling, name, ...) {
  node <- xml_add_sibling(sibling, name, ...)
  xml_set_namespace(node, uri = ssml_uri)
  node
}

# The child `name` of a worksheet, created by name at its place if missing.
worksheet_child <- function(doc, name) {
  ns <- ssml_ns
  node <- xml_find_first(doc, paste0("d1:", name), ns = ns)
  if (!inherits(node, "xml_missing")) {
    return(node)
  }
  sibling <- worksheet_next_child(doc, name)
  if (!is.null(sibling)) {
    return(ssml_add_sibling(sibling, name, .where = "before"))
  }
  ssml_add_child(doc, name)
}

# The first child of a worksheet that the schema puts after `name`, before
# which a `name` is inserted; NULL when there is none.
worksheet_next_child <- function(doc, name) {
  later <- worksheet_children_order[
    seq_along(worksheet_children_order) > match(name, worksheet_children_order)
  ]
  for (other in later) {
    sibling <- xml_find_first(doc, paste0("d1:", other), ns = ssml_ns)
    if (!inherits(sibling, "xml_missing")) {
      return(sibling)
    }
  }
  NULL
}

# A stored column width is a number of digits of the font of the Normal
# style, and its pixels are `width * digit`, with no padding: the padding
# only enters the count of characters the width dialog shows. The digit is
# rounded to a whole pixel, at 96 pixels to the inch.
xlsx_digit_pixels <- function(styles) {
  font <- styles$normal_font()
  size <- if (is.na(font$size)) 11 else font$size
  em <- xlsx_digit_em[font$name]
  if (
    is.na(em) &&
      !is.na(font$name) &&
      requireNamespace("gdtools", quietly = TRUE) &&
      gdtools::font_family_exists(font$name)
  ) {
    em <- max(
      gdtools::strings_sizes(
        as.character(0:9),
        fontname = font$name,
        fontsize = size
      )$width
    ) *
      72 /
      size
  }
  if (is.na(em)) {
    em <- xlsx_digit_em[["Calibri"]]
  }
  max(1, round(em * size * 96 / 72))
}

# The advance of a digit, as a fraction of the em, for the Normal fonts of
# the usual templates (read in the fonts: Calibri 1038 of 2048 units).
xlsx_digit_em <- c(
  Calibri = 1038 / 2048,
  Arial = 1139 / 2048,
  `Liberation Sans` = 1139 / 2048,
  Helvetica = 556 / 1000,
  `Times New Roman` = 1024 / 2048
)

inches_to_xlsx_width <- function(inches, digit) {
  round(inches * 96 / digit, 2)
}
xlsx_width_to_inches <- function(width, digit) {
  width * digit / 96
}

# Whether two ranges of cells, such as "A1:B2" and "B2:C3", share a cell.
ranges_overlap <- function(a, b) {
  bounds <- function(ref) {
    ends <- lapply(strsplit(ref, ":", fixed = TRUE)[[1]], parse_cell_ref)
    rows <- vapply(ends, `[[`, integer(1L), "row")
    cols <- vapply(ends, `[[`, integer(1L), "col")
    c(range(rows), range(cols))
  }
  p <- bounds(a)
  q <- bounds(b)
  p[1] <= q[2] && q[1] <= p[2] && p[3] <= q[4] && q[3] <= p[4]
}

#' @export
#' @title Merge cells of a sheet
#' @description Merge a range of cells of a sheet into one. The content of
#' the top left cell is the one shown. A range that overlaps a merge already
#' made is refused: a cell belongs to one merge at most.
#' @param x a workbook made with [read_xlsx()]
#' @param sheet the name of the sheet
#' @param ref the range, such as `"A1:C1"`; [xlsx_range_ref()] forms one
#' from row and column numbers.
#' @return the workbook
#' @examples
#' x <- read_xlsx()
#' x <- sheet_write_data(x, "a title over three columns", sheet = "Feuil1")
#' x <- sheet_merge_cells(x, sheet = "Feuil1", ref = "A1:C1")
#' print(x, target = tempfile(fileext = ".xlsx"))
sheet_merge_cells <- function(x, sheet, ref) {
  check_write_target(x, sheet)
  stop_if_not_scalar_character(ref, arg = "ref")
  # lower case is taken, as in an anchor of sheet_add_drawing()
  ref <- toupper(ref)
  if (!grepl("^[A-Z]+[0-9]+:[A-Z]+[0-9]+$", ref)) {
    cli::cli_abort(c(
      "Incorrect input for {.arg ref}.",
      "x" = "{.val {ref}} is not a range of cells.",
      "i" = "Write it as {.val A1:C3}."
    ))
  }
  ends <- lapply(strsplit(ref, ":", fixed = TRUE)[[1]], parse_cell_ref)
  if (identical(ends[[1]], ends[[2]])) {
    cli::cli_abort(c(
      "Incorrect input for {.arg ref}.",
      "x" = "{.val {ref}} is a single cell, and a merge covers two cells at least.",
      "i" = "Write a range such as {.val A1:C1}."
    ))
  }
  for (end in ends) {
    if (end$row + 1L > xlsx_max_rows || end$col + 1L > xlsx_max_cols) {
      cli::cli_abort(c(
        "Incorrect input for {.arg ref}.",
        "x" = "{.val {ref}} goes beyond the last cell of a sheet.",
        "i" = "A sheet ends at row {xlsx_max_rows} and column {.val XFD}."
      ))
    }
  }
  sheet_obj <- sheet_object(x, sheet)
  merges <- worksheet_child(sheet_obj$get(), "mergeCells")
  # a cell belongs to one merge at most: Excel repairs a file where two
  # merges overlap
  known <- xml_attr(xml_children(merges), "ref")
  overlapping <- known[vapply(known, ranges_overlap, logical(1L), ref)]
  if (length(overlapping)) {
    cli::cli_abort(c(
      "Cannot merge {.val {ref}} in sheet {.val {sheet}}.",
      "x" = "It overlaps the merged range{?s} {.val {overlapping}}.",
      "i" = "A cell belongs to one merge at most: merge ranges that do not overlap."
    ))
  }
  ssml_add_child(merges, "mergeCell", ref = ref)
  xml_attr(merges, "count") <- length(xml_children(merges))
  sheet_obj$save()
  x
}

#' @export
#' @title Set the widths of columns of a sheet
#' @description Set the widths of columns of a sheet, in inches,
#' centimetres or millimetres. 'Excel' counts a width in digits of the font
#' of the workbook, at most 255; the width given is converted, so that a
#' column of 1 inch prints 1 inch wide.
#' @param x a workbook made with [read_xlsx()]
#' @param sheet the name of the sheet
#' @param cols column numbers, from 1
#' @param widths widths, recycled to the length of `cols`
#' @param unit unit of `widths`, one of "in", "cm" or "mm"
#' @return the workbook
#' @examples
#' x <- read_xlsx()
#' x <- sheet_set_widths(x, sheet = "Feuil1", cols = 1:2, widths = c(2, 1))
#' print(x, target = tempfile(fileext = ".xlsx"))
sheet_set_widths <- function(x, sheet, cols, widths, unit = "in") {
  check_write_target(x, sheet)
  unit <- check_unit(unit, c("in", "cm", "mm"))
  cols <- check_indexes(cols, xlsx_max_cols, "cols")
  digit <- xlsx_digit_pixels(x$styles)
  # 'Excel' takes a width of 255 digits at most
  widths <- check_sizes(
    convin(unit = unit, x = widths),
    xlsx_width_to_inches(255, digit),
    "widths"
  )
  widths <- rep_len(widths, length(cols))
  chars <- inches_to_xlsx_width(widths, digit)
  sheet_obj <- sheet_object(x, sheet)
  cols_node <- worksheet_child(sheet_obj$get(), "cols")
  ns <- ssml_ns
  for (i in seq_along(cols)) {
    # a range holding the column is cut around it, keeping its attributes
    # on either side: two ranges that overlap make Excel repair the file
    holding <- xml_find_all(
      cols_node,
      sprintf("d1:col[@min<=%d and @max>=%d]", cols[i], cols[i]),
      ns = ns
    )
    for (node in holding) {
      attrs <- xml_attrs(node)
      lo <- as.integer(attrs[["min"]])
      hi <- as.integer(attrs[["max"]])
      xml_remove(node)
      for (part in list(c(lo, cols[i] - 1L), c(cols[i] + 1L, hi))) {
        if (part[1] <= part[2]) {
          attrs[["min"]] <- part[1]
          attrs[["max"]] <- part[2]
          do.call(ssml_add_child, c(list(cols_node, "col"), as.list(attrs)))
        }
      }
    }
    ssml_add_child(
      cols_node,
      "col",
      min = cols[i],
      max = cols[i],
      width = format(chars[i], digits = 15),
      customWidth = "1"
    )
  }
  # the columns in order: the schema reads them so
  nodes <- xml_children(cols_node)
  o <- order(as.integer(xml_attr(nodes, "min")))
  if (is.unsorted(o)) {
    for (n in nodes[o]) {
      xml_add_child(cols_node, n)
    }
    xml_remove(nodes)
  }
  sheet_obj$save()
  x
}

#' @export
#' @title Get the widths of columns of a sheet
#' @description Get the widths set on columns of a sheet, in the unit
#' [sheet_set_widths()] takes.
#' @inheritParams sheet_set_widths
#' @return a numeric vector of the length of `cols`, `NA` where a column
#' has no width of its own and follows the default of the sheet
#' @examples
#' x <- read_xlsx()
#' x <- sheet_set_widths(x, sheet = "Feuil1", cols = 2, widths = 1.5)
#' sheet_get_widths(x, sheet = "Feuil1", cols = 1:3)
sheet_get_widths <- function(x, sheet, cols, unit = "in") {
  check_write_target(x, sheet)
  unit <- check_unit(unit, c("in", "cm", "mm"))
  cols <- check_indexes(cols, xlsx_max_cols, "cols")
  ns <- ssml_ns
  nodes <- xml_find_all(
    sheet_object(x, sheet)$get(),
    "d1:cols/d1:col[@width]",
    ns = ns
  )
  lo <- as.integer(xml_attr(nodes, "min"))
  hi <- as.integer(xml_attr(nodes, "max"))
  chars <- as.numeric(xml_attr(nodes, "width"))
  out <- vapply(
    cols,
    function(j) {
      hit <- which(lo <= j & j <= hi)
      if (length(hit)) chars[hit[length(hit)]] else NA_real_
    },
    numeric(1L)
  )
  xlsx_width_to_inches(out, xlsx_digit_pixels(x$styles)) /
    convin(unit = unit, x = 1)
}

#' @export
#' @title Set the heights of rows of a sheet
#' @description Set the heights of rows of a sheet, at most 409 points (5.68
#' inches), the most 'Excel' takes. A row with no height of its own fits its
#' content.
#' @param x a workbook made with [read_xlsx()]
#' @param sheet the name of the sheet
#' @param rows row numbers, from 1
#' @param heights heights, recycled to the length of `rows`
#' @param unit unit of `heights`, one of "in", "cm" or "mm"
#' @return the workbook
#' @examples
#' x <- read_xlsx()
#' x <- sheet_set_heights(x, sheet = "Feuil1", rows = 1, heights = 0.5)
#' print(x, target = tempfile(fileext = ".xlsx"))
sheet_set_heights <- function(x, sheet, rows, heights, unit = "in") {
  check_write_target(x, sheet)
  unit <- check_unit(unit, c("in", "cm", "mm"))
  rows <- check_indexes(rows, xlsx_max_rows, "rows")
  # 'Excel' takes a row of 409 points at most
  heights <- check_sizes(convin(unit = unit, x = heights), 409 / 72, "heights")
  heights <- rep_len(heights, length(rows))
  sheet_object(x, sheet)$set_heights(rows, round(heights * 72, 2))
  x
}

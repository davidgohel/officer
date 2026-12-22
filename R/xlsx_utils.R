# Cell references and the checks shared by the Excel functions.

# The namespace of SpreadsheetML, and the prefix the XPath queries use for it.
ssml_uri <- "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
ssml_ns <- c(d1 = ssml_uri)

# The number n of parts named <prefix><n>.xml, and the name of the next one
# in a folder: sheet3.xml, drawing2.xml.
part_numbers <- function(files, prefix) {
  as.integer(sub(sprintf("^%s([0-9]+)\\.xml$", prefix), "\\1", files))
}
next_part_name <- function(dir, prefix) {
  files <- list.files(dir, pattern = sprintf("^%s[0-9]+\\.xml$", prefix))
  n <- if (length(files)) max(part_numbers(files, prefix)) + 1L else 1L
  sprintf("%s%d.xml", prefix, n)
}

# "A" -> 1, "AB" -> 28
col_to_int <- function(letters) {
  vapply(
    strsplit(letters, "", fixed = TRUE),
    function(ch) {
      v <- match(ch, LETTERS)
      as.integer(sum(v * 26^(rev(seq_along(v)) - 1L)))
    },
    integer(1L)
  )
}

# Parse an Excel cell reference (e.g. "C4", "AA12") into 0-based
# col/row indices used by OOXML <xdr:from>/<xdr:to>. Lowercase
# accepted. Errors on malformed input.
parse_cell_ref <- function(ref) {
  if (!is.character(ref) || length(ref) != 1L || is.na(ref) || !nzchar(ref)) {
    cli::cli_abort(c(
      "Invalid cell reference.",
      "x" = if (!is.character(ref)) {
        "Expected a single string but got {.obj_type_friendly {ref}}."
      } else if (length(ref) != 1L) {
        "{.arg ref} holds {length(ref)} values, and one is expected."
      } else {
        "{.arg ref} is {if (is.na(ref)) 'NA' else 'the empty string'}."
      },
      "i" = "A reference is letters then digits, as in {.val C4} or {.val AB12}."
    ))
  }
  m <- regmatches(ref, regexec("^([A-Za-z]+)([0-9]+)$", ref))[[1]]
  if (length(m) != 3L) {
    # Lower case on purpose: the tests of mschart 0.5.1, on CRAN, match it.
    cli::cli_abort(c(
      "invalid cell reference {.val {ref}}.",
      "x" = "A reference is letters then digits, as in {.val C4} or {.val AB12}."
    ))
  }
  letters_part <- toupper(m[2])
  row1 <- as.integer(m[3])
  if (row1 < 1L) {
    # Reachable with "A0": the pattern above accepts any digits, and row
    # numbering starts at 1.
    cli::cli_abort(c(
      "invalid cell reference {.val {ref}}.",
      "x" = "Rows are numbered from 1, so row {row1} does not exist."
    ))
  }
  list(col = col_to_int(letters_part) - 1L, row = row1 - 1L)
}

# validation helpers ----

validate_sheet_name <- function(label, call = parent.frame()) {
  stop_if_not_scalar_character(label, arg = "label", call = call)
  if (is.na(label)) {
    cli::cli_abort(
      c(
        "A sheet name cannot be {.code NA}.",
        "i" = "Give the sheet a name, as {.code label = \"Results\"}."
      ),
      call = call
    )
  }
  if (!nzchar(label)) {
    cli::cli_abort(
      c(
        "A sheet name cannot be empty.",
        "i" = "Give the sheet a name, as {.code label = \"Results\"}."
      ),
      call = call
    )
  }
  if (nchar(label) > 31L) {
    cli::cli_abort(
      c(
        "Sheet name {.val {label}} has {nchar(label)} characters.",
        "i" = "'Excel' takes 31 at most: shorten it."
      ),
      call = call
    )
  }
  bad <- regmatches(label, gregexpr("[][*?/\\\\:]", label))[[1]]
  if (length(bad)) {
    cli::cli_abort(
      c(
        "Sheet name {.val {label}} holds {.val {unique(bad)}}.",
        "i" = "'Excel' does not take {.val {c('[', ']', '*', '?', '/', '\\\\', ':')}} in a sheet name."
      ),
      call = call
    )
  }
  if (tolower(label) == "history") {
    cli::cli_abort(
      c(
        "{.val {label}} cannot name a sheet.",
        "i" = "'Excel' keeps the name {.val History} for itself: choose another one."
      ),
      call = call
    )
  }
  if (grepl("^'|'$", label)) {
    cli::cli_abort(
      c(
        "Sheet name {.val {label}} starts or ends with a single quote.",
        "i" = "'Excel' does not take one there: remove it."
      ),
      call = call
    )
  }
  invisible(label)
}

# The size of a sheet of Excel.
xlsx_max_rows <- 1048576L
xlsx_max_cols <- 16384L

# `start_row` and `start_col` as integers, refused when they are not a cell
# of a sheet, or when the `n_rows` x `n_cols` cells written from there do not
# fit in one.
check_cell_start <- function(
  start_row,
  start_col,
  n_rows = 1L,
  n_cols = 1L,
  call = parent.frame()
) {
  for (arg in c("start_row", "start_col")) {
    v <- if (arg == "start_row") start_row else start_col
    if (
      !is.numeric(v) || length(v) != 1L || is.na(v) || v < 1 || v != round(v)
    ) {
      cli::cli_abort(
        c(
          "Incorrect input for {.arg {arg}}.",
          "x" = "It is {.val {v}}, and a row or a column is a whole number from 1.",
          "i" = "Rows and columns are numbered from 1, as in 'Excel': {.code {arg} = 1}."
        ),
        call = call
      )
    }
  }
  last_row <- start_row + max(n_rows, 1L) - 1
  last_col <- start_col + max(n_cols, 1L) - 1
  if (last_row > xlsx_max_rows || last_col > xlsx_max_cols) {
    cli::cli_abort(
      c(
        "The cells written do not fit in a sheet.",
        "x" = "They reach row {last_row} and column {last_col}.",
        "i" = "A sheet of 'Excel' has {xlsx_max_rows} rows and {xlsx_max_cols} columns."
      ),
      call = call
    )
  }
  list(row = as.integer(start_row), col = as.integer(start_col))
}

# Rows or columns given as indexes, refused unless whole numbers from 1 to
# the size of a sheet.
check_indexes <- function(v, max, arg, call = parent.frame()) {
  if (
    !is.numeric(v) ||
      !length(v) ||
      anyNA(v) ||
      any(v < 1 | v > max) ||
      any(v != round(v))
  ) {
    cli::cli_abort(
      c(
        "Incorrect input for {.arg {arg}}.",
        "x" = "{.arg {arg}} must be whole numbers from 1 to {max}.",
        "i" = "Rows and columns are numbered from 1, as in 'Excel'."
      ),
      call = call
    )
  }
  as.integer(v)
}

# Sizes given in inches, refused unless positive and at most `max` inches,
# the most 'Excel' takes.
check_sizes <- function(v, max, arg, call = parent.frame()) {
  if (!is.numeric(v) || !length(v) || anyNA(v) || any(v <= 0)) {
    cli::cli_abort(
      c(
        "Incorrect input for {.arg {arg}}.",
        "x" = "{.arg {arg}} must be positive numbers.",
        "i" = "Leave a row or a column out to keep the size of the sheet."
      ),
      call = call
    )
  }
  if (any(v > max)) {
    cli::cli_abort(
      c(
        "Incorrect input for {.arg {arg}}.",
        "x" = "{.val {max(v)}} inches is more than 'Excel' takes.",
        "i" = "The most is {round(max, 2)} inches."
      ),
      call = call
    )
  }
  v
}

# The checks a function that writes into a sheet starts with.
check_write_target <- function(x, sheet, call = parent.frame()) {
  stop_if_not_class(x, "rxlsx", arg = "x", call = call)
  check_sheet_exists(x, sheet, call = call)
}

check_sheet_exists <- function(x, sheet, call = parent.frame()) {
  stop_if_not_scalar_character(sheet, arg = "sheet", call = call)
  available <- x$worksheets$sheet_names()
  if (!sheet %in% available) {
    cli::cli_abort(
      c(
        "Sheet {.val {sheet}} not found.",
        "i" = "Available sheets: {.val {available}}."
      ),
      call = call
    )
  }
  invisible(sheet)
}

# Convert integer column index to Excel letter (1=A, 2=B, ..., 27=AA)
int_to_col <- function(x) {
  vapply(
    x,
    function(n) {
      if (is.na(n)) {
        return(NA_character_)
      }
      col <- ""
      while (n > 0) {
        n <- n - 1L
        col <- paste0(LETTERS[n %% 26L + 1L], col)
        n <- n %/% 26L
      }
      col
    },
    character(1L)
  )
}

# References for formulas ----
#
# The one place where officer forms the references a formula of a workbook
# holds, for its own use and for the packages that write formulas into a
# workbook (mschart, flextable): a sheet name quoted as Excel wants it, a
# cell or a range, the letters of a column. The text returned is the
# formula, not escaped for XML: the writer of the XML escapes it.

# A sheet name needs quotes unless it is made of ASCII letters, digits and
# `_`, does not start with a digit, and cannot be read as a cell reference
# ("A1", "XFD1", "R1C1") or a boolean.
xlsx_sheet_needs_quotes <- function(sheet) {
  !grepl("^[A-Za-z_][A-Za-z0-9_]*$", sheet) ||
    grepl("^[A-Za-z]{1,3}[0-9]+$", sheet) ||
    grepl("^[Rr][0-9]*[Cc][0-9]*$", sheet) ||
    toupper(sheet) %in% c("TRUE", "FALSE")
}

#' @export
#' @title A sheet name as a formula refers to it
#' @description Quote a sheet name as 'Excel' wants it in a formula: between
#' single quotes when it holds anything but ASCII letters, digits and `_`,
#' starts with a digit or could be read as a cell reference, with a single
#' quote inside the name doubled. A name that needs no quotes is returned as
#' it is, as 'Excel' writes it.
#'
#' The result is the text of the formula, not escaped for XML: escape it when
#' writing it into an XML part.
#' @param sheet a sheet name, a single string.
#' @return a single string.
#' @seealso [xlsx_range_ref()] for a reference to cells of the sheet.
#' @family references in a workbook
#' @examples
#' xlsx_sheet_ref("Sheet1")
#' xlsx_sheet_ref("my sheet")
#' xlsx_sheet_ref("it's")
xlsx_sheet_ref <- function(sheet) {
  stop_if_not_scalar_character(sheet, arg = "sheet")
  if (is.na(sheet) || !nzchar(sheet)) {
    cli::cli_abort(c(
      "Incorrect input for {.arg sheet}.",
      "x" = "It is {if (is.na(sheet)) 'NA' else 'the empty string'}, and a sheet has a name.",
      "i" = "Give the name of the sheet, as {.code sheet = \"Results\"}."
    ))
  }
  if (!xlsx_sheet_needs_quotes(sheet)) {
    return(sheet)
  }
  paste0("'", gsub("'", "''", sheet, fixed = TRUE), "'")
}

#' @export
#' @title A cell or a range as a formula refers to it
#' @description Form the reference to a cell or a range of cells, such as
#' `$A$2:$A$3`, preceded by its sheet when one is given, such as
#' `'it''s'!$A$2:$A$3`. The sheet name is quoted by [xlsx_sheet_ref()].
#'
#' The result is the text of the formula, not escaped for XML: escape it when
#' writing it into an XML part.
#' @param sheet a sheet name, or `NULL` for a reference without its sheet.
#' @param from_row,from_col the first cell, its row and column numbers, from 1.
#' @param to_row,to_col the last cell; the first cell when left out, which
#' gives the reference of a single cell.
#' @param absolute whether the reference is absolute, with `$`, as a chart
#' wants it.
#' @return a single string.
#' @family references in a workbook
#' @examples
#' xlsx_range_ref("Sheet1", 1, 2)
#' xlsx_range_ref("it's", from_row = 2, from_col = 1, to_row = 3, to_col = 1)
#' xlsx_range_ref(NULL, 2, 1, 3, 2, absolute = FALSE)
xlsx_range_ref <- function(
  sheet = NULL,
  from_row,
  from_col,
  to_row = from_row,
  to_col = from_col,
  absolute = TRUE
) {
  check_cell_start(from_row, from_col)
  check_cell_start(to_row, to_col)
  if (to_row < from_row || to_col < from_col) {
    cli::cli_abort(c(
      "The last cell comes before the first one.",
      "x" = "First: row {from_row}, column {from_col}; last: row {to_row}, column {to_col}.",
      "i" = "Give the top left cell as {.arg from_row} and {.arg from_col}."
    ))
  }
  d <- if (isTRUE(absolute)) "$" else ""
  cell <- function(r, c) paste0(d, int_to_col(as.integer(c)), d, as.integer(r))
  ref <- cell(from_row, from_col)
  if (to_row != from_row || to_col != from_col) {
    ref <- paste0(ref, ":", cell(to_row, to_col))
  }
  if (is.null(sheet)) ref else paste0(xlsx_sheet_ref(sheet), "!", ref)
}

#' @export
#' @title The letters of columns
#' @description The letters 'Excel' gives to columns: 1 is `"A"`, 27 is
#' `"AA"`, 16384, the last column of a sheet, is `"XFD"`.
#' @param cols column numbers, from 1 to 16384.
#' @return a character vector of the length of `cols`.
#' @family references in a workbook
#' @examples
#' xlsx_col_letters(c(1, 26, 27, 16384))
xlsx_col_letters <- function(cols) {
  if (
    !is.numeric(cols) ||
      anyNA(cols) ||
      any(cols < 1 | cols > xlsx_max_cols) ||
      any(cols != round(cols))
  ) {
    cli::cli_abort(c(
      "Incorrect input for {.arg cols}.",
      "x" = "Columns are whole numbers from 1 to {xlsx_max_cols}.",
      "i" = "1 is {.val A}, {xlsx_max_cols} is {.val XFD}."
    ))
  }
  int_to_col(as.integer(cols))
}

#' @export
#' @title Check a sheet name
#' @description Check that a name can name a sheet of a workbook, as
#' [add_sheet()] does: not empty, 31 characters at most, none of the
#' characters `*`, `?`, `/`, `\`, `:`, `[` and `]`, no single quote at its
#' start or its end, and not
#' `"History"`, which 'Excel' keeps for itself. A name already taken is
#' checked by [add_sheet()], which knows the workbook: 'Excel' compares names
#' without case.
#' @param name the name to check.
#' @return `name`, invisibly; an error when it cannot name a sheet.
#' @family references in a workbook
#' @examples
#' xlsx_check_sheet_name("Results")
#' try(xlsx_check_sheet_name("a/b"))
xlsx_check_sheet_name <- function(name) {
  validate_sheet_name(name, call = environment())
  invisible(name)
}

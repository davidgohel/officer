# Writing into the cells of a sheet: sheet_write_data() and its methods.

#' @export
#' @title Write data to a sheet
#' @description Write values into the cells of a sheet, from the cell at
#' `start_row` and `start_col`. Several calls can write to different places of
#' the same sheet; a cell written twice keeps the last value.
#'
#' What can be written:
#' - a `data.frame`: its names in the first row, then its rows. Numbers,
#'   dates, date-times and logical values are written as such, so that
#'   'Excel' can compute with them; the rest as text.
#' - a `character` vector: one cell per element, down a column, or along a
#'   row with `direction = "horizontal"`.
#' - a paragraph made with [fpar()]: one cell of formatted text (font, size,
#'   colour, bold, italic, underline, strikethrough, superscript and
#'   subscript).
#' - a [block_list()] of paragraphs: one cell per paragraph, down a column or
#'   along a row.
#'
#' A missing value gives an empty cell. A date-time is written as R shows it,
#' in the time zone of its column: 'Excel' has no time zone.
#'
#' A cell of 'Excel' holds text only. In a paragraph, a line break is written
#' as the character a cell shows, and a tab as a character the cell keeps and
#' does not show, 'Excel' having no tab stops; a link and a bookmark keep
#' their text, and an image, an equation, a field or a footnote are left out,
#' with a warning; put an image or an equation in a drawing with
#' [sheet_add_drawing()]. An infinite value is left out the same way.
#'
#' @param x a workbook made with [read_xlsx()]
#' @param value what to write: a `data.frame`, a `character` vector, a
#' [fpar()] or a [block_list()]
#' @param sheet the name of a sheet of the workbook
#' @param start_row,start_col the row and the column of the first cell, from
#' 1, as in 'Excel'.
#' @param ... method-specific arguments. In particular,
#' `direction = "vertical"` (default) or `"horizontal"` is honoured by
#' the `character` and `block_list` methods, and `fp_c`, a [fp_cell()],
#' by the `fpar` and `block_list` methods: the background, the borders,
#' the vertical alignment and the text direction of the cell. The
#' horizontal alignment is the one of the paragraph ([fp_par()]). A
#' border is written as one of the words of 'Excel', which has no widths:
#' 'hair', 'thin' (about 0.75 points), 'medium' (1.5) or 'thick' (2.25),
#' 'dashed' or 'mediumDashed', 'dotted' or 'double'.
#' @return the workbook
#' @seealso [sheet_merge_cells()], [sheet_set_widths()] and
#' [sheet_set_heights()] to lay out what was written.
#' @example inst/examples/example-sheet_write_data.R
sheet_write_data <- function(
  x,
  value,
  sheet,
  start_row = 1L,
  start_col = 1L,
  ...
) {
  UseMethod("sheet_write_data", value)
}

#' @export
sheet_write_data.default <- function(x, value, sheet, ...) {
  chkDots(...)
  cli::cli_abort(c(
    "No {.fn sheet_write_data} method for an object of class
     {.cls {class(value)[1]}}.",
    "i" = "Supported inputs: {.cls data.frame}, {.cls character},
           {.cls fpar}, {.cls block_list}."
  ))
}

#' @export
sheet_write_data.data.frame <- function(
  x,
  value,
  sheet,
  start_row = 1L,
  start_col = 1L,
  ...
) {
  chkDots(...)
  check_write_target(x, sheet)
  at <- check_cell_start(start_row, start_col, nrow(value) + 1L, ncol(value))
  start_row <- at$row
  start_col <- at$col

  infinite <- sum(vapply(
    value,
    function(col) if (is.numeric(col)) sum(is.infinite(col)) else 0L,
    numeric(1L)
  ))
  if (infinite > 0) {
    warn_left_out(c(
      "{infinite} infinite value{?s} left out of the workbook: a cell of
       'Excel' holds no infinity.",
      "i" = "{cli::qty(infinite)}The cell{?s} {?is/are} left empty. Replace
             {.code Inf} before writing to keep a mark of {?it/them}."
    ))
  }

  # resolve style IDs for date/datetime columns
  date_xf <- NULL
  datetime_xf <- NULL
  for (j in seq_len(ncol(value))) {
    col <- value[[j]]
    if (inherits(col, "POSIXct") && is.null(datetime_xf)) {
      datetime_xf <- x$styles$get_xf_id(22L)
    } else if (inherits(col, "Date") && is.null(date_xf)) {
      date_xf <- x$styles$get_xf_id(14L)
    }
  }

  texts <- c(
    list(names(value)),
    lapply(value, function(col) {
      if (is.character(col) || is.factor(col)) as.character(col) else NULL
    })
  )
  new_cells <- df_to_cells(
    value,
    start_row,
    start_col,
    date_xf = date_xf,
    datetime_xf = datetime_xf,
    wrap_xf = wrap_xf_for(x$styles, texts)
  )

  write_cells_into_sheet(
    x,
    sheet,
    new_cells$rows,
    new_cells$cols,
    new_cells$cells
  )
}

# Shared plumbing: cells (their row, column and XML) into the store of the
# target sheet, written once by print().
write_cells_into_sheet <- function(x, sheet, rows, cols, cells) {
  sheet_object(x, sheet)$add_cells(rows, cols, cells)
  x
}

# The cells of a data.frame, its names as a header row: a list of their
# rows, columns and XML
df_to_cells <- function(
  data,
  start_row = 1L,
  start_col = 1L,
  date_xf = NULL,
  datetime_xf = NULL,
  wrap_xf = NULL
) {
  nr <- nrow(data)
  nc <- ncol(data)
  col_indices <- seq(start_col, length.out = nc)
  col_letters <- int_to_col(col_indices)
  header_row <- start_row
  data_rows <- seq(start_row + 1L, length.out = nr)

  # header cells
  header_cells <- text_cells(
    sprintf("%s%d", col_letters, header_row),
    names(data),
    wrap_xf
  )

  # data cells: matrix (nr x nc)
  cell_matrix <- matrix(NA_character_, nrow = nr, ncol = nc)
  for (j in seq_len(nc)) {
    col <- data[[j]]
    refs <- sprintf("%s%d", col_letters[j], data_rows)
    if (inherits(col, "POSIXct") && !is.null(datetime_xf)) {
      # Excel has no time zone: the time is written as R shows it, in the
      # time zone of the column, as writexl and openxlsx do
      wall <- as.POSIXct(format(col, "%Y-%m-%d %H:%M:%OS6"), tz = "UTC")
      num_val <- sprintf("%.10f", (as.numeric(wall) / 86400) + 25569)
      cells <- sprintf(
        "<c r=\"%s\" s=\"%d\"><v>%s</v></c>",
        refs,
        datetime_xf,
        num_val
      )
      cells[is.na(col)] <- empty_cells(refs[is.na(col)])
    } else if (inherits(col, "Date") && !is.null(date_xf)) {
      num_val <- sprintf("%.17G", as.numeric(col) + 25569)
      cells <- sprintf(
        "<c r=\"%s\" s=\"%d\"><v>%s</v></c>",
        refs,
        date_xf,
        num_val
      )
      cells[is.na(col)] <- empty_cells(refs[is.na(col)])
    } else if (is.logical(col)) {
      cells <- sprintf(
        "<c r=\"%s\" t=\"b\"><v>%d</v></c>",
        refs,
        as.integer(col)
      )
      cells[is.na(col)] <- empty_cells(refs[is.na(col)])
    } else if (is.numeric(col)) {
      val_str <- sprintf("%.17G", col)
      cells <- sprintf("<c r=\"%s\"><v>%s</v></c>", refs, val_str)
      # an infinity has no number in a workbook: the cell is left empty
      left_out <- is.na(col) | is.infinite(col)
      cells[left_out] <- empty_cells(refs[left_out])
    } else {
      cells <- text_cells(refs, as.character(col), wrap_xf)
    }
    cell_matrix[, j] <- cells
  }

  list(
    rows = c(rep(header_row, nc), rep(data_rows, times = nc)),
    cols = c(col_indices, rep(col_indices, each = nr)),
    cells = c(header_cells, as.vector(cell_matrix))
  )
}

# The rows, columns and references of n cells written down a column
# ("vertical") or along a row ("horizontal").
cell_positions <- function(start_row, start_col, n, direction) {
  if (direction == "vertical") {
    rows <- seq(start_row, length.out = n)
    cols <- rep(start_col, n)
  } else {
    rows <- rep(start_row, n)
    cols <- seq(start_col, length.out = n)
  }
  list(rows = rows, cols = cols, refs = sprintf("%s%d", int_to_col(cols), rows))
}

wrap_xf_for <- function(styles, texts) {
  has_break <- any(vapply(
    texts,
    function(t) any(grepl("\n", t, fixed = TRUE), na.rm = TRUE),
    logical(1L)
  ))
  if (has_break) styles$get_style_id(wrap_text = TRUE) else NULL
}

# A cell with no value, where a value is missing.
empty_cells <- function(refs) {
  sprintf("<c r=\"%s\"/>", refs)
}

# The longest text a cell of Excel holds.
xlsx_max_chars <- 32767L

# Text that a cell can hold: the control characters XML does not allow are
# removed, and a text longer than a cell holds is cut, each with a warning:
# what a format cannot write is left out, and said.
xlsx_cell_text <- function(text) {
  bad <- "[\\x01-\\x08\\x0B\\x0C\\x0E-\\x1F]"
  has_bad <- !is.na(text) & grepl(bad, text, perl = TRUE)
  if (any(has_bad)) {
    text[has_bad] <- gsub(bad, "", text[has_bad], perl = TRUE)
    warn_left_out(c(
      "{sum(has_bad)} text{?s} held control characters, left out of the workbook.",
      "i" = "XML, the format of a workbook, does not allow them."
    ))
  }
  too_long <- !is.na(text) & nchar(text) > xlsx_max_chars
  if (any(too_long)) {
    text[too_long] <- substr(text[too_long], 1L, xlsx_max_chars)
    warn_left_out(c(
      "{sum(too_long)} text{?s} cut to {xlsx_max_chars} characters.",
      "i" = "It is the most a cell of 'Excel' holds."
    ))
  }
  text
}

text_cells <- function(refs, text, wrap_xf = NULL) {
  text <- xlsx_cell_text(text)
  style <- rep("", length(text))
  if (!is.null(wrap_xf)) {
    style[!is.na(text) & grepl("\n", text, fixed = TRUE)] <- sprintf(
      " s=\"%d\"",
      wrap_xf
    )
  }
  cells <- sprintf(
    "<c r=\"%s\"%s t=\"inlineStr\"><is><t xml:space=\"preserve\">%s</t></is></c>",
    refs,
    style,
    htmlEscapeCopy(text)
  )
  missing <- is.na(text)
  cells[missing] <- empty_cells(refs[missing])
  cells
}

# --- Richtext cell helpers ------------------------------------------------
# Convert one `ftext`-style chunk (list with $value and $pr = fp_text)
# to a spreadsheetml <r><rPr>...</rPr><t xml:space="preserve">...</t></r>.
# Bare-string chunks from `fpar()` are normalised upstream via
# `fortify_fpar()`.
chunk_to_xlsx_run <- function(chunk) {
  pr <- chunk$pr %||% fp_text_lite()
  rpr_parts <- character(0)
  if (isTRUE(pr$bold)) {
    rpr_parts <- c(rpr_parts, "<b/>")
  }
  if (isTRUE(pr$italic)) {
    rpr_parts <- c(rpr_parts, "<i/>")
  }
  if (isTRUE(pr$underlined)) {
    rpr_parts <- c(rpr_parts, "<u/>")
  }
  if (isTRUE(pr$strike)) {
    rpr_parts <- c(rpr_parts, "<strike/>")
  }
  if (!is.na(pr$font.size)) {
    rpr_parts <- c(rpr_parts, sprintf("<sz val=\"%g\"/>", pr$font.size))
  }
  if (!is.na(pr$color) && !identical(pr$color, "transparent")) {
    rpr_parts <- c(
      rpr_parts,
      sprintf("<color rgb=\"FF%s\"/>", hex_color(pr$color))
    )
  }
  if (!is.na(pr$font.family)) {
    rpr_parts <- c(
      rpr_parts,
      sprintf("<rFont val=\"%s\"/>", htmlEscapeCopy(pr$font.family))
    )
  }
  if (identical(pr$vertical.align, "superscript")) {
    rpr_parts <- c(rpr_parts, "<vertAlign val=\"superscript\"/>")
  } else if (identical(pr$vertical.align, "subscript")) {
    rpr_parts <- c(rpr_parts, "<vertAlign val=\"subscript\"/>")
  }

  rpr <- if (length(rpr_parts)) {
    paste0("<rPr>", paste0(rpr_parts, collapse = ""), "</rPr>")
  } else {
    ""
  }

  sprintf(
    "<r>%s<t xml:space=\"preserve\">%s</t></r>",
    rpr,
    htmlEscapeCopy(xlsx_cell_text(chunk$value))
  )
}

# The runs of a cell for the chunks of a paragraph. A cell holds text: a
# line break and a tab become the characters a cell shows, a bookmark and a
# link keep their text, and what a cell has no form for is left out.
# `lost` names what was left out, for one warning by the caller: what a
# format cannot write is left out, and said.
xlsx_runs <- function(chunks) {
  runs <- character(0)
  lost <- character(0)
  for (chunk in chunks) {
    if (inherits(chunk, "run_linebreak")) {
      runs <- c(runs, chunk_to_xlsx_run(ftext("\n")))
    } else if (inherits(chunk, "run_tab")) {
      runs <- c(runs, chunk_to_xlsx_run(ftext("\t")))
    } else if (inherits(chunk, "run_bookmark")) {
      inner <- xlsx_runs(chunk$run)
      runs <- c(runs, inner$runs)
      lost <- c(lost, "bookmark name", inner$lost)
    } else if (inherits(chunk, "hyperlink_ftext")) {
      runs <- c(runs, chunk_to_xlsx_run(chunk))
      lost <- c(lost, "link")
    } else if (inherits(chunk, "ftext")) {
      runs <- c(runs, chunk_to_xlsx_run(chunk))
    } else {
      lost <- c(lost, xlsx_chunk_kind(chunk))
    }
  }
  list(runs = runs, lost = lost)
}

# What a chunk a cell cannot hold is, as a warning names it.
xlsx_chunk_kind <- function(chunk) {
  kinds <- c(
    external_img = "image",
    run_equation = "equation",
    run_word_field = "field",
    run_autonum = "field",
    run_reference = "field",
    run_footnote = "footnote",
    run_pagebreak = "page break",
    run_columnbreak = "column break"
  )
  known <- intersect(class(chunk), names(kinds))
  if (length(known)) kinds[[known[1]]] else class(chunk)[1]
}

# One warning for what the cells of one call left out.
warn_left_out_of_cells <- function(lost) {
  if (!length(lost)) {
    return(invisible())
  }
  counts <- table(lost)
  kinds <- sprintf("%s (%d)", names(counts), as.integer(counts))
  warn_left_out(c(
    "Left out of the cells of the workbook: {kinds}.",
    "i" = "A cell of 'Excel' holds text.",
    "i" = if (any(lost %in% c("image", "equation"))) {
      "An image or an equation goes in a drawing, with {.fn sheet_add_drawing}."
    }
  ))
}

# Convert a fpar to the <is>...</is> body of an inline-string cell; what was
# left out is in the attribute "lost".
fpar_to_inlinestr <- function(fpar) {
  done <- xlsx_runs(fortify_fpar(fpar))
  body <- if (!length(done$runs)) {
    "<is><t xml:space=\"preserve\"/></is>"
  } else {
    paste0("<is>", paste0(done$runs, collapse = ""), "</is>")
  }
  structure(body, lost = done$lost)
}

# Build the full <c r="..."> cell for a fpar at a given ref, with the
# index of a cell format when there is one; what was left out is in the
# attribute "lost".
fpar_to_cell_xml <- function(fpar, ref, style = NULL) {
  body <- fpar_to_inlinestr(fpar)
  cell <- sprintf(
    "<c r=\"%s\"%s t=\"inlineStr\">%s</c>",
    ref,
    if (is.null(style)) "" else sprintf(" s=\"%d\"", style),
    body
  )
  structure(cell, lost = attr(body, "lost"))
}

# --- sheet_write_data methods: character, fpar, block_list ----------------

#' @export
sheet_write_data.character <- function(
  x,
  value,
  sheet,
  start_row = 1L,
  start_col = 1L,
  direction = c("vertical", "horizontal"),
  ...
) {
  chkDots(...)
  check_write_target(x, sheet)
  direction <- match.arg(direction)
  n <- length(value)
  vertical <- direction == "vertical"
  start <- check_cell_start(
    start_row,
    start_col,
    if (vertical) n else 1L,
    if (vertical) 1L else n
  )
  start_row <- start$row
  start_col <- start$col

  at <- cell_positions(start_row, start_col, n, direction)
  rows <- at$rows
  cols <- at$cols
  refs <- at$refs

  cells <- text_cells(refs, value, wrap_xf_for(x$styles, list(value)))

  write_cells_into_sheet(x, sheet, rows, cols, cells)
}

#' @export
sheet_write_data.fpar <- function(
  x,
  value,
  sheet,
  start_row = 1L,
  start_col = 1L,
  fp_c = NULL,
  ...
) {
  chkDots(...)
  warn_transparency_left_out("a workbook", value, fp_c)
  warn_text_background_left_out("a workbook", value)
  check_write_target(x, sheet)
  at <- check_cell_start(start_row, start_col)
  start_row <- at$row
  start_col <- at$col

  ref <- sprintf("%s%d", int_to_col(start_col), start_row)
  style <- NULL
  if (!is.null(fp_c)) {
    stop_if_not_class(fp_c, "fp_cell", arg = "fp_c")
    style <- xlsx_cell_style(x$styles, fp_c, value$fp_p$text.align)
  }
  cell <- fpar_to_cell_xml(value, ref, style)
  if (is.null(fp_c)) {
    style <- xlsx_text_style(x$styles, cell, value$fp_p$text.align)
    if (!is.null(style)) {
      cell <- fpar_to_cell_xml(value, ref, style)
    }
  }
  warn_left_out_of_cells(attr(cell, "lost"))

  write_cells_into_sheet(x, sheet, start_row, start_col, as.vector(cell))
}

#' @export
sheet_write_data.block_list <- function(
  x,
  value,
  sheet,
  start_row = 1L,
  start_col = 1L,
  direction = c("vertical", "horizontal"),
  fp_c = NULL,
  ...
) {
  chkDots(...)
  warn_transparency_left_out("a workbook", value, fp_c)
  warn_text_background_left_out("a workbook", value)
  check_write_target(x, sheet)
  direction <- match.arg(direction)
  vertical <- direction == "vertical"
  n_items <- length(value)
  start <- check_cell_start(
    start_row,
    start_col,
    if (vertical) n_items else 1L,
    if (vertical) 1L else n_items
  )
  start_row <- start$row
  start_col <- start$col

  # only fpar items are rendered -- skip non-fpar blocks with a warning
  is_fpar <- vapply(value, inherits, logical(1), what = "fpar")
  if (!all(is_fpar)) {
    warn_left_out(c(
      paste0(
        "{.fn sheet_write_data} writes only the {.cls fpar} items of a ",
        "{.cls block_list}: {sum(!is_fpar)} item{?s} left out."
      ),
      "i" = "Wrap text in {.fn officer::fpar} for it to be written."
    ))
  }
  fpars <- value[is_fpar]
  n <- length(fpars)
  if (n == 0L) {
    return(invisible(x))
  }

  at <- cell_positions(start_row, start_col, n, direction)
  rows <- at$rows
  cols <- at$cols
  refs <- at$refs

  if (!is.null(fp_c)) {
    stop_if_not_class(fp_c, "fp_cell", arg = "fp_c")
  }
  cells <- lapply(
    seq_len(n),
    function(i) {
      if (!is.null(fp_c)) {
        style <- xlsx_cell_style(x$styles, fp_c, fpars[[i]]$fp_p$text.align)
        return(fpar_to_cell_xml(fpars[[i]], refs[i], style))
      }
      cell <- fpar_to_cell_xml(fpars[[i]], refs[i], NULL)
      style <- xlsx_text_style(x$styles, cell, fpars[[i]]$fp_p$text.align)
      if (is.null(style)) cell else fpar_to_cell_xml(fpars[[i]], refs[i], style)
    }
  )
  warn_left_out_of_cells(unlist(lapply(cells, attr, "lost")))

  write_cells_into_sheet(x, sheet, rows, cols, vapply(cells, as.vector, ""))
}

#' @export
#' @title Write paragraphs into cells of a sheet
#' @description Write paragraphs made with [fpar()], each into the cell at its
#' own row and column, in one call. It writes what [sheet_write_data()] writes
#' for one paragraph, and is much faster than one call per cell when there
#' are many: a table of thousands of cells.
#'
#' A cell of 'Excel' holds text only: what a paragraph holds that a cell
#' cannot is left out, with one warning for the call, as with
#' [sheet_write_data()].
#' @param x a workbook made with [read_xlsx()]
#' @param value a list of paragraphs made with [fpar()], or a [block_list()]
#' of them: one per cell
#' @param sheet the name of a sheet of the workbook
#' @param rows,cols the row and the column of each cell, from 1, as in
#' 'Excel': as many as there are paragraphs.
#' @param fp_c `NULL`, one [fp_cell()] for every cell, or a list of them, one
#' per cell: the background, the borders, the vertical alignment and the text
#' direction of the cell. The horizontal alignment is the one of the
#' paragraph ([fp_par()]).
#' @return the workbook
#' @seealso [sheet_write_data()], [sheet_merge_cells()]
#' @example inst/examples/example-sheet_write_cells.R
sheet_write_cells <- function(x, value, sheet, rows, cols, fp_c = NULL) {
  check_write_target(x, sheet)
  value <- unclass(value)
  if (!is.list(value) || !all(vapply(value, inherits, NA, what = "fpar"))) {
    cli::cli_abort(c(
      "Incorrect input for {.arg value}.",
      "x" = "{.arg value} must be a list of paragraphs made with {.fn fpar}.",
      "i" = "Write a {.cls data.frame} or a {.cls character} vector with {.fn sheet_write_data}."
    ))
  }
  n <- length(value)
  rows <- check_indexes(rows, xlsx_max_rows, "rows")
  cols <- check_indexes(cols, xlsx_max_cols, "cols")
  if (length(rows) != n || length(cols) != n) {
    cli::cli_abort(c(
      "{.arg rows} and {.arg cols} must have one value per paragraph.",
      "x" = "There are {n} paragraph{?s}, {length(rows)} row{?s} and {length(cols)} column{?s}."
    ))
  }
  if (inherits(fp_c, "fp_cell")) {
    fp_c <- rep(list(fp_c), n)
  }
  if (!is.null(fp_c)) {
    if (!is.list(fp_c) || length(fp_c) != n ||
      !all(vapply(fp_c, inherits, NA, what = "fp_cell"))) {
      cli::cli_abort(c(
        "Incorrect input for {.arg fp_c}.",
        "x" = "{.arg fp_c} must be one {.fn fp_cell} or a list of {n}, one per paragraph."
      ))
    }
  }
  distinct_cells <- unique(fp_c)
  do.call(
    warn_transparency_left_out,
    c(list("a workbook", structure(value, class = "block_list")), distinct_cells)
  )
  warn_text_background_left_out("a workbook", structure(value, class = "block_list"))

  refs <- sprintf("%s%d", int_to_col(cols), rows)
  aligns <- vapply(value, function(p) as.character(p$fp_p$text.align %||% NA), "")
  styles <- NULL
  if (!is.null(fp_c)) {
    which_cell <- match(fp_c, distinct_cells)
    key <- paste(which_cell, aligns)
    first <- !duplicated(key)
    ids <- vapply(which(first), function(i) {
      as.integer(xlsx_cell_style(x$styles, fp_c[[i]], aligns[i]))
    }, 1L)
    styles <- ids[match(key, key[first])]
  }
  cells <- lapply(seq_len(n), function(i) {
    if (!is.null(styles)) {
      return(fpar_to_cell_xml(value[[i]], refs[i], styles[i]))
    }
    cell <- fpar_to_cell_xml(value[[i]], refs[i], NULL)
    style <- xlsx_text_style(x$styles, cell, aligns[i])
    if (is.null(style)) cell else fpar_to_cell_xml(value[[i]], refs[i], style)
  })
  warn_left_out_of_cells(unlist(lapply(cells, attr, "lost")))

  write_cells_into_sheet(x, sheet, rows, cols, vapply(cells, as.vector, ""))
}

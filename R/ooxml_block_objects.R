# caption ----

#' @export
#' @title Caption block
#' @description Create a representation of a
#' caption that can be used for cross reference.
#' @param label a scalar character representing label to display
#' @param style paragraph style name
#' @param autonum an object generated with function [run_autonum]
#' @examples
#' library(officer)
#'
#' run_num <- run_autonum(seq_id = "tab", pre_label = "tab. ",
#'   bkm = "mtcars_table")
#' caption <- block_caption("mtcars table",
#'   style = "Normal",
#'   autonum = run_num
#' )
#'
#' doc_1 <- read_docx()
#' doc_1 <- body_add(doc_1, "A title", style = "heading 1")
#' doc_1 <- body_add(doc_1, "Hello world!", style = "Normal")
#' doc_1 <- body_add(doc_1, caption)
#' doc_1 <- body_add(doc_1, mtcars, style = "table_template")
#'
#' print(doc_1, target = tempfile(fileext = ".docx"))
#' @family block functions for reporting
block_caption <- function(label, style = NULL, autonum = NULL) {
  if (is.null(style)) {
    style <- "Normal"
  }

  z <- list(
    label = label,
    autonum = autonum,
    style = style
  )

  class(z) <- c("block_caption", "block")
  z
}

#' @export
print.block_caption <- function(x, ...) {
  if (is.null(x$autonum)) {
    auton <- "[autonum off]"
  } else {
    auton <- "[autonum on]"
  }
  cat("caption ", auton, ": ", x$label, "\n", sep = "")
}

to_wml_block_caption_officer <- function(x, add_ns = FALSE) {
  open_tag <- wp_ns_no
  if (add_ns) {
    open_tag <- wp_ns_yes
  }

  autonum <- ""
  if (!is.null(x$autonum)) {
    autonum <- to_wml(x$autonum)
  }

  run_str <- sprintf(
    "<w:r><w:t xml:space=\"preserve\">%s</w:t></w:r>",
    htmlEscapeCopy(x$label)
  )
  run_str <- paste0(autonum, run_str)

  out <- sprintf(
    "%s<w:pPr><w:pStyle w:pstlname=\"%s\"/></w:pPr>%s</w:p>",
    open_tag,
    x$style,
    run_str
  )

  out
}
to_wml_block_caption_pandoc <- function(x, bookdown_id = NULL) {
  if (is.null(x$label)) {
    return("")
  }

  autonum <- ""
  if (!is.null(x$autonum)) {
    autonum <- paste("`", to_wml(x$autonum), "`{=openxml}", sep = "")
  }

  run_str <- paste0(autonum, htmlEscapeCopy(x$label))

  paste0(
    if (!is.null(x$style)) paste0("\n\n::: {custom-style=\"", x$style, "\"}"),
    "\n\n",
    # "<caption>\n\n",
    if (!is.null(bookdown_id)) bookdown_id,
    run_str,
    # "\n\n</caption>",
    if (!is.null(x$style)) paste0("\n:::\n"),
    "\n\n"
  )
}

#' @export
to_wml.block_caption <- function(x, add_ns = FALSE, knitting = FALSE, ...) {
  if (knitting) {
    to_wml_block_caption_pandoc(x, bookdown_id = list(...)$bookdown_id)
  } else {
    to_wml_block_caption_officer(x, add_ns = add_ns)
  }
}


# toc ----

#' @export
#' @title Table of content for 'Word'
#' @description Create a representation of a table
#' of content for Word documents.
#' @param level max title level of the table
#' @param style optional. If not NULL, its value is used as style in the
#' document that will be used to build entries of the TOC.
#' 'Word' reads the style name in the language of its interface: a custom
#' style with the name a built-in style takes in that language is not found,
#' and the table is empty. For example, a custom style named "Légende" in a
#' French 'Word', where it is the name of the built-in "Caption" style. Give
#' such a style another name.
#' @param seq_id optional. If not NULL, its value is used as sequence
#' identifier in the document that will be used to build entries of the
#' TOC. See also [run_autonum()] to specify a sequence identifier.
#' @param separator unused, no effect
#' @examples
#' block_toc(level = 2)
#' block_toc(style = "Table Caption")
#' @family block functions for reporting
block_toc <- function(level = 3, style = NULL, seq_id = NULL, separator = ";") {
  z <- list(
    level = level,
    style = style,
    seq_id = seq_id,
    separator = separator
  )
  class(z) <- c("block_toc", "block")

  z
}

#' @export
print.block_toc <- function(x, ...) {
  if (is.null(x$style) && is.null(x$seq_id)) {
    cat("TOC - max level: ", x$level, "\n", sep = "")
  } else if (!is.null(x$style)) {
    cat("TOC for style: ", x$style, "\n", sep = "")
  } else if (!is.null(x$seq_id)) {
    cat("TOC for seq identifier: ", x$seq_id, "\n", sep = "")
  }
}

#' @export
to_wml.block_toc <- function(x, add_ns = FALSE, ...) {
  open_tag <- wp_ns_no
  if (add_ns) {
    open_tag <- wp_ns_yes
  }

  if (is.null(x$style) && is.null(x$seq_id)) {
    out <- paste0(
      open_tag,
      "<w:pPr/>",
      to_wml(
        run_word_field(
          field = sprintf(
            "TOC \\o \"1-%.0f\" \\h \\z \\u",
            x$level
          )
        )
      ),
      "</w:p>"
    )
  } else if (!is.null(x$style)) {
    out <- paste0(
      open_tag,
      "<w:pPr/>",
      to_wml(
        run_word_field(
          field = sprintf(
            "TOC \\h \\z \\t \"%s\"",
            x$style
          )
        )
      ),
      "</w:p>"
    )
  } else if (!is.null(x$seq_id)) {
    out <- paste0(
      open_tag,
      "<w:pPr/>",
      to_wml(
        run_word_field(
          field = sprintf("TOC \\h \\z \\c \"%s\"", x$seq_id)
        )
      ),
      "</w:p>"
    )
  }

  out
}

# pour_docx ----

#' @export
#' @title External Word document placeholder
#' @description Pour the content of a docx file in the resulting docx
#' from an 'R Markdown' document.
#' @param file external docx file path
#' @examples
#' library(officer)
#' docx <- tempfile(fileext = ".docx")
#' doc <- read_docx()
#' doc <- body_add(doc, iris[1:20,], style = "table_template")
#' print(doc, target = docx)
#'
#' target <- tempfile(fileext = ".docx")
#' doc_1 <- read_docx()
#' doc_1 <- body_add(doc_1, block_pour_docx(docx))
#' print(doc_1, target = target)
#' @family block functions for reporting
block_pour_docx <- function(file) {
  if (!file.exists(file)) {
    cli::cli_abort(
      c(
        "Cannot pour {.file {file}}",
        "x" = "No such file.",
        "i" = if (!startsWith(file, "/")) {
          "A relative path is read from {.path {getwd()}}."
        }
      )
    )
  }
  if (!grepl("\\.docx$", file, ignore.case = TRUE)) {
    cli::cli_abort(
      c(
        "Cannot pour {.file {file}}",
        "x" = "Only a {.val .docx} file can be poured, and this is {.val {tools::file_ext(file)}}.",
        "i" = "An older {.val .doc} has to be saved as {.val .docx} from Word first."
      )
    )
  }
  # The whole path is written into the r:id attribute of <w:altChunk>, so any
  # character XML forbids there breaks the document. `&` was the only one
  # checked; `"`, `<` and `>` reached xml2 and failed with "attributes
  # construct error [65]", naming neither the file nor the cause. Measured
  # 2026-12-16.
  fautifs <- c("&", "\"", "<", ">")
  fautifs <- fautifs[vapply(fautifs, grepl, logical(1), x = file, fixed = TRUE)]
  if (length(fautifs)) {
    cli::cli_abort(
      c(
        "Cannot pour {.file {file}}",
        "x" = "The path holds {.val {fautifs}}, which cannot be written in the document.",
        "i" = "Every folder of the path counts, not only the file name."
      )
    )
  }
  # Only the file name becomes the name of a part inside the package and the
  # target of its relationship, where a space is not valid. A folder of the
  # path may hold one: measured on 2026-12-16, judged in Word.
  if (grepl(" ", basename(file), fixed = TRUE)) {
    cli::cli_abort(
      c(
        "Cannot pour {.file {file}}",
        "x" = "The file name {.val {basename(file)}} holds a space.",
        "i" = "It becomes the name of a part of the document, where a space is not valid.",
        "i" = "Rename the file; a folder of the path may hold a space."
      )
    )
  }

  z <- list(file = file)
  class(z) <- c("block_pour_docx", "block")
  z
}

#' @export
print.block_pour_docx <- function(x, ...) {
  cat("Pour docx: ", x$file, "\n", sep = "")
}

#' @export
to_wml.block_pour_docx <- function(x, add_ns = FALSE, ...) {
  ns_str <- ""
  if (add_ns) {
    ns_str <- "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
  }
  out <- paste0("<w:altChunk ", ns_str, "r:id=\"", x$file, "\"/>")
  out
}


# section ----

#' @export
#' @title Section for 'Word'
#' @description Create a representation of a section.
#'
#' A section affects preceding paragraphs or tables; i.e.
#' a section starts at the end of the previous section (or the beginning of
#' the document if no preceding section exists), and stops where the
#' section is declared.
#'
#' When a new landscape section is needed, it is recommended to add a block_section
#' with `type = "continuous"`, to add the content to be appened in the new section
#' and finally to add a block_section with `page_size = page_size(orient = "landscape")`.
#' @param property section properties defined with function [prop_section]
#' @examples
#' ps <- prop_section(
#'   page_size = page_size(orient = "landscape"),
#'   page_margins = page_mar(top = 2),
#'   type = "continuous"
#' )
#' block_section(ps)
#' @family block functions for reporting
block_section <- function(property) {
  z <- list(
    property = property
  )
  class(z) <- c("block_section", "block")

  z
}

#' @export
print.block_section <- function(x, ...) {
  cat("----- end of section: ", "\n", sep = "")
}

#' @export
to_wml.block_section <- function(x, add_ns = FALSE, ...) {
  open_tag <- wp_ns_no
  if (add_ns) {
    open_tag <- wp_ns_yes
  }

  out <- paste0(open_tag, "<w:pPr>", to_wml(x$property), "</w:pPr></w:p>")

  out
}


# table properties ----

#' @export
#' @title Table conditional formatting
#' @description Tables can be conditionally formatted based on few properties as
#' whether the content is in the first row, last row, first column, or last
#' column, or whether the rows or columns are to be banded.
#' @param first_row,last_row apply or remove formatting from the first or last row in the table.
#' @param first_column,last_column apply or remove formatting from the first or last column in the table.
#' @param no_hband,no_vband don't display odd and even rows or columns with
#' alternating shading for ease of reading.
#' @note
#' You must define a format for first_row, first_column and other properties
#' if you need to use them. The format is defined in a docx template.
#' @examples
#' table_conditional_formatting(first_row = TRUE, first_column = TRUE)
#' @family functions for table definition
table_conditional_formatting <- function(
  first_row = TRUE,
  first_column = FALSE,
  last_row = FALSE,
  last_column = FALSE,
  no_hband = FALSE,
  no_vband = TRUE
) {
  z <- list(
    first_row = first_row,
    first_column = first_column,
    last_row = last_row,
    last_column = last_column,
    no_hband = no_hband,
    no_vband = no_vband
  )
  class(z) <- c("table_conditional_formatting")
  z
}

#' @export
to_wml.table_conditional_formatting <- function(x, add_ns = FALSE, ...) {
  paste0(
    "<w:tblLook w:firstRow=\"",
    as.integer(x$first_row),
    "\" w:lastRow=\"",
    as.integer(x$last_row),
    "\" w:firstColumn=\"",
    as.integer(x$first_column),
    "\" w:lastColumn=\"",
    as.integer(x$last_column),
    "\" w:noHBand=\"",
    as.integer(x$no_hband),
    "\" w:noVBand=\"",
    as.integer(x$no_vband),
    "\"/>"
  )
}

#' @export
to_pml.table_conditional_formatting <- function(x, add_ns = FALSE, ...) {
  expr_ <- paste0(
    " firstRow=\"%.0f\" lastRow=\"%.0f\"",
    " firstColumn=\"%.0f\" lastColumn=\"%.0f\"",
    " bandRow=\"%.0f\" bandCol=\"%.0f\""
  )
  sprintf(
    expr_,
    x$first_row,
    x$last_row,
    x$first_column,
    x$last_column,
    !x$no_hband,
    !x$no_vband
  )
}

table_layout_types <- c("autofit", "fixed")


#' @export
#' @title Algorithm for table layout
#' @description When a table is displayed in a document, it can
#' either be displayed using a fixed width or autofit layout algorithm:
#'
#' * fixed: uses fixed widths for columns. The width of the table is not
#' changed regardless of the contents of the cells.
#' * autofit: uses the contents of each cell and the table width to
#' determine the final column widths.
#' @param type 'autofit' or 'fixed' algorithm. Default to 'autofit'.
#' @family functions for table definition
table_layout <- function(type = "autofit") {
  if (!isTRUE(type %in% table_layout_types)) {
    stop_not_a_choice(type, table_layout_types, arg = "type")
  }

  z <- list(type = type)
  class(z) <- "table_layout"
  z
}

#' @export
to_wml.table_layout <- function(x, add_ns = FALSE, ...) {
  sprintf("<w:tblLayout w:type=\"%s\"/>", x$type)
}

table_layout_width_units <- c("in", "pct")

#' @export
#' @title Preferred width for a table
#' @description Define the preferred width for a table.
#' @section Word:
#' All widths in a table are considered preferred because widths of
#' columns can conflict and the table layout rules can require a
#' preference to be overridden.
#' @param width value of the preferred width of the table.
#' @param unit unit of the width. Possible values are 'in' (inches) and 'pct' (percent)
#' @family functions for table definition
table_width <- function(width = 1, unit = "pct") {
  if (!isTRUE(unit %in% table_layout_width_units)) {
    stop_not_a_choice(unit, table_layout_width_units, arg = "unit")
  }

  z <- list(width = width, unit = unit)
  class(z) <- "table_width"
  z
}
#' @export
to_wml.table_width <- function(x, add_ns = FALSE, ...) {
  if (x$unit %in% "pct") {
    tbl_width <- sprintf(
      "<w:tblW w:type=\"pct\" w:w=\"%.0f\"/>",
      x$width * 5000
    )
  } else {
    tbl_width <- sprintf(
      "<w:tblW w:type=\"dxa\" w:w=\"%.0f\"/>",
      x$width * 1440
    )
  }
  tbl_width
}

#' @export
#' @title Column widths of a table
#' @description The function defines the size of each column of a table.
#' @param widths Column widths expressed in inches.
#' @family functions for table definition
table_colwidths <- function(widths = NULL) {
  z <- list(widths = widths)
  class(z) <- "table_colwidths"
  z
}

#' @export
#' @title Paragraph styles for columns
#' @description The function defines the paragraph styles for columns.
#' @param stylenames a named character vector, names are column names, values are
#' paragraph styles associated with each column. If a column is not
#' specified, default value 'Normal' is used.
#' Another form is as a named list, the list names are the styles
#' and the contents are column names to be formatted with the
#' corresponding style.
#' @family functions for table definition
#' @examples
#' library(officer)
#'
#' stylenames <- c(
#'   vs = "centered", am = "centered",
#'   gear = "centered", carb = "centered"
#' )
#'
#' doc_1 <- read_docx()
#' doc_1 <- body_add_table(doc_1,
#'   value = mtcars, style = "table_template",
#'   stylenames = table_stylenames(stylenames = stylenames)
#' )
#'
#' print(doc_1, target = tempfile(fileext = ".docx"))
#'
#'
#' stylenames <- list(
#'   "centered" = c("vs", "am", "gear", "carb")
#' )
#'
#' doc_2 <- read_docx()
#' doc_2 <- body_add_table(doc_2,
#'   value = mtcars, style = "table_template",
#'   stylenames = table_stylenames(stylenames = stylenames)
#' )
#'
#' print(doc_2, target = tempfile(fileext = ".docx"))
table_stylenames <- function(stylenames = list()) {
  if (length(stylenames) > 0 && is.null(attr(stylenames, "names"))) {
    cli::cli_abort(c(
      "Incorrect input for {.arg stylenames}",
      "x" = "{.arg stylenames} has no names.",
      "i" = "A name is a style of the document, and its value the columns it applies to: {.code list(\"Normal\" = c(\"Sepal.Length\"))}."
    ))
  }

  if (length(stylenames) > 0 && is.list(stylenames)) {
    .l <- lengths(stylenames)
    zz <- inverse.rle(
      structure(
        list(
          lengths = .l,
          values = names(stylenames)
        ),
        class = "rle"
      )
    )
    names(zz) <- as.character(unlist(stylenames))
    stylenames <- as.list(zz)
  } else if (is.character(stylenames)) {
    stylenames <- as.list(stylenames)
  }

  z <- list(stylenames = stylenames)
  class(z) <- "table_stylenames"
  z
}

#' @export
#' @importFrom utils modifyList
to_wml.table_stylenames <- function(x, add_ns = FALSE, dat, ...) {
  stylenames <- rep("Normal", ncol(dat))
  names(stylenames) <- colnames(dat)
  stylenames <- as.list(stylenames)
  # restrict to only existing cols
  x$stylenames <- x$stylenames[names(x$stylenames) %in% colnames(dat)]
  stylenames <- modifyList(stylenames, val = x$stylenames)
  stylenames <- lapply(stylenames, function(x) {
    sprintf("<w:pStyle w:pstlname=\"%s\"/>", x)
  })
  stylenames
}

#' @export
to_wml.table_colwidths <- function(x, add_ns = FALSE, ...) {
  if (length(x$widths) < 1) {
    return("")
  }
  grid_col_str <- sprintf("<w:gridCol w:w=\"%.0f\"/>", x$widths * 1440)
  grid_col_str <- paste(grid_col_str, collapse = "")
  paste0("<w:tblGrid>", grid_col_str, "</w:tblGrid>")
}

#' @export
#' @title Table properties
#' @description Define table properties such as fixed or autofit layout,
#' table width in the document, eventually column widths.
#' @param style table style to be used to format table
#' @param layout layout defined by [table_layout()],
#' @param width table width in the document defined by [table_width()]
#' @param stylenames columns styles defined by [table_stylenames()]
#' @param colwidths column widths defined by [table_colwidths()]
#' @param align table alignment (one of left, center or right)
#' @param tcf conditional formatting settings defined by [table_conditional_formatting()]
#' @param word_title alternative text for Word table (used as title of the table)
#' @param word_description alternative text for Word table (used as description of the table)
#' @examples
#' prop_table()
#' to_wml(prop_table())
#' @family functions for table definition
prop_table <- function(
  style = NA_character_,
  layout = table_layout(),
  width = table_width(),
  stylenames = table_stylenames(),
  colwidths = table_colwidths(),
  tcf = table_conditional_formatting(),
  align = "center",
  word_title = NULL,
  word_description = NULL
) {
  z <- list(
    style = style,
    layout = layout,
    width = width,
    colsizes = colwidths,
    stylenames = stylenames,
    tcf = tcf,
    align = align,
    word_title = word_title,
    word_description = word_description
  )
  class(z) <- c("prop_table")
  z
}

#' @export
to_wml.prop_table <- function(x, add_ns = FALSE, base_document = NULL, ...) {
  style <- NA_character_
  if (!is.null(x$style) && !is.na(x$style)) {
    if (is.null(x$style) && !is.null(base_document$default_styles$table)) {
      style <- base_document$default_styles$table
    } else {
      style <- x$style
    }
  }

  tbl_layout <- to_wml(x$layout, add_ns = add_ns)

  width <- ""
  if (!is.null(x$width) && "autofit" %in% x$layout$type) {
    width <- to_wml(x$width, add_ns = add_ns)
  }

  colwidths <- to_wml(x$colsizes, add_ns = add_ns)
  tcf <- to_wml(x$tcf, add_ns = add_ns)
  paste0(
    "<w:tblPr>",
    if (!is.null(x$word_title)) {
      paste0("<w:tblCaption w:val=\"", htmlEscapeCopy(x$word_title), "\"/>")
    },
    if (!is.null(x$word_description)) {
      paste0(
        "<w:tblDescription w:val=\"",
        htmlEscapeCopy(x$word_description),
        "\"/>"
      )
    },
    if (!is.na(style)) paste0("<w:tblStyle w:tstlname=\"", style, "\"/>"),
    tbl_layout,
    sprintf("<w:jc w:val=\"%s\"/>", x$align),
    width,
    tcf,
    "</w:tblPr>",
    if (x$layout$type %in% "fixed") colwidths
  )
}


# table ----
table_docx <- function(
  x,
  header,
  style_id,
  properties,
  alignment = NULL,
  add_ns = FALSE,
  base_document = base_document
) {
  open_tag <- tbl_ns_no
  if (add_ns) {
    open_tag <- tbl_ns_yes
  }

  str <- paste0(
    open_tag,
    to_wml(properties, add_ns = add_ns, base_document = base_document)
  )

  stylenames <- to_wml(
    properties$stylenames,
    base_document = base_document,
    dat = x
  )
  stylenames <- unlist(stylenames)
  stylenames <- as.character(stylenames)

  if (is.null(alignment)) {
    alignment <- rep("", ncol(x))
  } else {
    alignment <- match.arg(
      alignment,
      c("left", "right", "center"),
      several.ok = TRUE
    )
    if (length(alignment) < ncol(x)) {
      alignment <- rep(alignment, length.out = ncol(x))
    }
    alignment <- sprintf("<w:jc w:val=\"%s\"/>", alignment)
  }

  header_str <- character(length = 0L)
  if (header) {
    header_str <- paste0(
      "<w:tr><w:trPr><w:tblHeader/></w:trPr>",
      paste0(
        "<w:tc><w:p>",
        sprintf("<w:pPr>%s%s</w:pPr>", stylenames, alignment),
        "<w:r><w:t>",
        htmlEscapeCopy(enc2utf8(colnames(x))),
        "</w:t></w:r></w:p></w:tc>",
        collapse = ""
      ),
      "</w:tr>"
    )
  }
  as_tc <- function(x, align, stylenames) {
    paste0(
      "<w:tc><w:p>",
      sprintf("<w:pPr>%s%s</w:pPr>", stylenames, align),
      "<w:r><w:t>",
      htmlEscapeCopy(enc2utf8(x)),
      "</w:t></w:r></w:p></w:tc>"
    )
  }
  z <- mapply(as_tc, x, alignment, stylenames, SIMPLIFY = FALSE)
  z <- do.call(paste0, z)
  z <- paste0("<w:tr>", z, "</w:tr>", collapse = "")

  paste0(str, header_str, z, "</w:tbl>")
}

table_pptx <- function(
  x,
  style_id,
  col_width,
  row_height,
  tcf,
  header = TRUE,
  alignment = NULL
) {
  str <- paste0(
    "<a:tbl>",
    sprintf("<a:tblPr %s>", to_pml(tcf)),
    sprintf("<a:tableStyleId>%s</a:tableStyleId>", style_id),
    "</a:tblPr>",
    "<a:tblGrid>",
    paste0(
      sprintf("<a:gridCol w=\"%.0f\"/>", rep(col_width, length(x))),
      collapse = ""
    ),
    "</a:tblGrid>"
  )

  as_tc <- function(x, align) {
    paste0(
      "<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>",
      "<a:pPr algn=\"",
      align,
      "\"/>",
      "<a:r><a:t>",
      htmlEscapeCopy(enc2utf8(x)),
      "</a:t></a:r></a:p></a:txBody></a:tc>"
    )
  }

  if (is.null(alignment)) {
    alignment <- rep("r", ncol(x))
  } else {
    alignment <- match.arg(alignment, c("l", "r", "ctr"), several.ok = TRUE)
  }

  header_str <- character(length = 0L)
  if (header) {
    header_str <- paste0(
      sprintf("<a:tr h=\"%.0f\">", row_height),
      paste0(as_tc(colnames(x), align = alignment), collapse = ""),
      "</a:tr>"
    )
  }

  z <- mapply(as_tc, x, alignment, SIMPLIFY = FALSE)
  z <- do.call(paste0, z)
  z <- paste0(
    sprintf("<a:tr h=\"%.0f\">", row_height),
    z,
    "</a:tr>",
    collapse = ""
  )

  z <- paste0(str, header_str, z, "</a:tbl>")
  z <- paste0(
    "<a:graphic>",
    "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\">",
    z,
    "</a:graphicData>",
    "</a:graphic>"
  )
}


#' @export
#' @title Table block
#' @description Create a representation of a table
#' @param x a data.frame to add as a table
#' @param header display header if TRUE
#' @param properties table properties, see [prop_table()].
#' Table properties are not handled identically between Word and PowerPoint
#' output format. They are fully supported with Word but for PowerPoint (which
#' does not handle as many things as Word for tables), only conditional
#' formatting properties are supported.
#' @param alignment alignment for each columns, 'l' for left, 'r' for right
#' and 'c' for center. Default to NULL.
#' @examples
#' block_table(x = head(iris))
#'
#' block_table(x = mtcars, header = TRUE,
#'   properties = prop_table(
#'     tcf = table_conditional_formatting(
#'       first_row = TRUE, first_column = TRUE)
#'   ))
#' @family block functions for reporting
#' @seealso [prop_table()]
block_table <- function(
  x,
  header = TRUE,
  properties = prop_table(),
  alignment = NULL
) {
  stop_if_not_class(x, "data.frame", arg = "x")
  if (inherits(x, "tbl_df")) {
    x <- as.data.frame(
      x,
      check.names = FALSE,
      stringsAsFactors = FALSE
    )
  }

  z <- list(
    x = x,
    header = header,
    properties = properties,
    alignment = alignment
  )
  class(z) <- c("block_table", "block")

  z
}

#' @export
#' @importFrom utils str
print.block_table <- function(x, ...) {
  str(x$x)
}

#' @export
to_wml.block_table <- function(x, add_ns = FALSE, base_document = NULL, ...) {
  value <- characterise_df(x$x)

  out <- table_docx(
    x = value,
    header = x$header,
    properties = x$properties,
    alignment = x$alignment,
    base_document = base_document,
    add_ns = add_ns
  )

  out
}

#' @export
to_pml.block_table <- function(
  x,
  add_ns = FALSE,
  left = 0,
  top = 0,
  width = 3,
  height = 3,
  bg = "transparent",
  rot = 0,
  label = "",
  ph = "<p:ph/>",
  ...
) {
  stop_if_not_color(bg, arg = "bg")

  bg_str <- solid_fill_pml(bg)

  xfrm_str <- p_xfrm_str(
    left = left,
    top = top,
    width = width,
    height = height,
    rot = rot
  )
  if (is.null(ph) || is.na(ph)) {
    ph <- "<p:ph/>"
  }
  value <- characterise_df(x$x)
  value_str <- table_pptx(
    value,
    style_id = x$properties$style,
    alignment = x$alignment,
    col_width = as.integer((width / ncol(x$x)) * 914400),
    row_height = as.integer((height / nrow(x$x)) * 914400),
    tcf = x$properties$tcf,
    header = x$header
  )

  id <- uuid_generate()
  str <- paste0(
    "<p:graphicFrame xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\">",
    "<p:nvGraphicFramePr>",
    sprintf(
      "<p:cNvPr id=\"%s\" name=\"%s\"/>",
      id,
      htmlEscapeCopy(label, attribute = TRUE)
    ),
    "<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp=\"1\"/></p:cNvGraphicFramePr>",
    sprintf("<p:nvPr>%s</p:nvPr>", ph),
    "</p:nvGraphicFramePr>",
    xfrm_str,
    bg_str,
    value_str,
    "</p:graphicFrame>"
  )
  str
}

# fpar ----

#' @export
#' @title Formatted paragraph
#' @description Create a paragraph representation by concatenating
#' formatted text or images. The result can be inserted in a Word document
#' or a PowerPoint presentation and can also be inserted in a [block_list()]
#' call.
#'
#' All its arguments will be concatenated to create a paragraph where chunks of
#' text and images are associated with formatting properties.
#'
#' `fpar()` supports [ftext()], [external_img()], `run_*()` functions
#' (i.e. [run_autonum()], [run_word_field()]) when output is Word, and simple strings.
#'
#' Default text and paragraph formatting properties can also be modified
#' with function `update()`.
#'
#' @param ... cot objects ([ftext()], [external_img()])
#' @param fp_p paragraph formatting properties, see [fp_par()]
#' @param fp_t default text formatting properties. This is used as
#' text formatting properties when simple text is provided as argument,
#' see [fp_text()].
#' @param fp_mark text formatting properties of the paragraph mark (the
#' pilcrow, the end of the paragraph) in 'Word' and RTF documents, see
#' [fp_text()]. `NULL` (default) leaves the paragraph mark as the style of
#' the paragraph formats it. The paragraph mark gives its height to an
#' empty paragraph and to the last line of a paragraph: for example,
#' `fpar(fp_mark = fp_text_lite(font.size = 1, hidden = TRUE))` is an empty
#' paragraph that takes no room. Its shading color is not used.
#' @param values a list of cot objects. If provided, argument `...` will be ignored.
#' @param object fpar object
#' @examples
#' fpar(ftext("hello", shortcuts$fp_bold()))
#'
#' # mix text and image -----
#' img.file <- file.path( R.home("doc"), "html", "logo.jpg" )
#'
#' bold_face <- shortcuts$fp_bold(font.size = 12)
#' bold_redface <- update(bold_face, color = "red")
#' fpar_1 <- fpar(
#'   "Hello World, ",
#'   ftext("how ", prop = bold_redface ),
#'   external_img(src = img.file, height = 1.06/2, width = 1.39/2),
#'   ftext(" you?", prop = bold_face ) )
#' fpar_1
#'
#' img_in_par <- fpar(
#'   external_img(src = img.file, height = 1.06/2, width = 1.39/2),
#'   fp_p = fp_par(text.align = "center") )
#' @family block functions for reporting
#' @seealso [block_list()], [body_add_fpar()], [ph_with()]
fpar <- function(
  ...,
  fp_p = fp_par(word_style = NA_character_),
  fp_t = fp_text_lite(),
  values = NULL,
  fp_mark = NULL
) {
  stop_if_not_class(fp_mark, "fp_text", arg = "fp_mark", null_ok = TRUE)
  out <- list()

  if (is.null(values)) {
    values <- list(...)
  }

  out$chunks <- values
  out$fp_p <- fp_p
  out$fp_t <- fp_t
  out$fp_mark <- fp_mark
  class(out) <- c("fpar", "block")
  out
}

#' @export
#' @rdname fpar
#' @importFrom stats update
update.fpar <- function(object, fp_p = NULL, fp_t = NULL, fp_mark = NULL, ...) {
  if (!is.null(fp_p)) {
    object$fp_p <- fp_p
  }
  if (!is.null(fp_t)) {
    object$fp_t <- fp_t
  }
  if (!is.null(fp_mark)) {
    object$fp_mark <- fp_mark
  }

  object
}


fortify_fpar <- function(x) {
  lapply(x$chunks, function(chk) {
    if (!inherits(chk, c("cot", "run"))) {
      chk <- ftext(text = format(chk), prop = x$fp_t)
    }
    chk
  })
}


#' @export
as.data.frame.fpar <- function(x, ...) {
  chks <- fortify_fpar(x)
  chks <- chks[vapply(chks, function(x) inherits(x, "ftext"), logical(1))]
  chks <- mapply(
    function(x) {
      data.frame(
        value = x$value,
        size = x$pr$font.size,
        bold = x$pr$bold,
        italic = x$pr$italic,
        font.family = x$pr$font.family,
        stringsAsFactors = FALSE
      )
    },
    chks,
    SIMPLIFY = FALSE
  )
  rbind_match_columns(chks)
}


#' @export
to_wml.fpar <- function(x, add_ns = FALSE, style_id = NULL, ...) {
  open_tag <- wp_ns_no
  if (add_ns) {
    open_tag <- wp_ns_yes
  }
  if (is.null(style_id)) {
    par_style <- ppr_wml(x$fp_p)
  } else {
    par_style <- paste0(
      "<w:pPr><w:pStyle w:val=\"",
      style_id,
      "\"/></w:pPr>"
    )
  }

  if (!is.null(x$fp_mark)) {
    par_style <- sub(
      "</w:pPr>$",
      paste0(rpr_wml(paragraph_mark_properties(x$fp_mark)), "</w:pPr>"),
      par_style
    )
  }

  chks <- fortify_fpar(x)
  if (is_equation_par(chks)) {
    z <- equation_par_wml(chks, x$fp_p)
  } else {
    z <- lapply(chks, to_wml)
    z$collapse <- ""
    z <- do.call(paste0, z)
  }
  paste0(open_tag, par_style, z, "</w:p>")
}

# The text properties of a paragraph mark: a shading has no meaning there.
paragraph_mark_properties <- function(x) {
  x$shading.color <- NA_character_
  x
}

#' @export
to_pml.fpar <- function(x, add_ns = FALSE, ...) {
  open_tag <- ap_ns_no
  if (add_ns) {
    open_tag <- ap_ns_yes
  }

  par_style <- ppr_pml(x$fp_p)
  chks <- fortify_fpar(x)
  if (is_equation_par(chks)) {
    z <- equation_par_pml(chks, x$fp_p)
  } else {
    z <- lapply(chks, to_pml)
    z$collapse <- ""
    z <- do.call(paste0, z)
  }
  paste0(open_tag, par_style, z, "</a:p>")
}


#' @export
to_html.fpar <- function(x, add_ns = FALSE, ...) {
  par_style <- ppr_css(x$fp_p)
  chks <- fortify_fpar(x)
  z <- lapply(chks, to_html, display = is_equation_par(chks))
  z$collapse <- ""
  z <- do.call(paste0, z)
  sprintf("<p style=\"%s\">%s</p>", par_style, z)
}

# block_list -----

#' @export
#' @title List of blocks
#' @description A list of blocks can be used to gather
#' several blocks (paragraphs, tables, ...) into a single
#' object. The result can be added into a Word document or a
#' PowerPoint presentation.
#' @param ... a list of blocks. When output is only for
#' Word, objects of class [external_img()] can
#' also be used in fpar construction to mix text and images
#' in a single paragraph. Supported objects are:
#' [block_caption()], [block_pour_docx()], [block_section()],
#' [block_table()], [block_toc()], [fpar()], [plot_instr()].
#' @examples
#' # block list ------
#'
#' img.file <- file.path( R.home("doc"), "html", "logo.jpg" )
#' fpt_blue_bold <- fp_text(color = "#006699", bold = TRUE)
#' fpt_red_italic <- fp_text(color = "#C32900", italic = TRUE)
#'
#'
#' ## This can be only be used in a MS word output as pptx does
#' ## not support paragraphs made of text and images.
#' ## (actually it can be used but image will not appear in the
#' ## pptx output)
#' value <- block_list(
#'   fpar(ftext("hello world", fpt_blue_bold)),
#'   fpar(ftext("hello", fpt_blue_bold), " ",
#'        ftext("world", fpt_red_italic)),
#'   fpar(
#'     ftext("hello world", fpt_red_italic),
#'           external_img(
#'             src = img.file, height = 1.06, width = 1.39)))
#' value
#'
#' doc <- read_docx()
#' doc <- body_add(doc, value)
#' print(doc, target = tempfile(fileext = ".docx"))
#'
#'
#' value <- block_list(
#'   fpar(ftext("hello world", fpt_blue_bold)),
#'   fpar(ftext("hello", fpt_blue_bold), " ",
#'        ftext("world", fpt_red_italic)),
#'   fpar(
#'     ftext("blah blah blah", fpt_red_italic)))
#' value
#'
#' doc <- read_pptx()
#' doc <- add_slide(doc, "Title and Content")
#' doc <- ph_with(doc, value, location = ph_location_type(type = "body"))
#' print(doc, target = tempfile(fileext = ".pptx"))
#' @seealso [ph_with()], [body_add_blocks()], [fpar()]
#' @family block functions for reporting
block_list <- function(...) {
  x <- list(...)
  z <- list()
  for (i in x) {
    if (inherits(i, "block")) {
      z <- append(z, list(i))
    } else if (inherits(i, "flextable")) {
      z <- append(z, list(i))
    } else if (is.character(i)) {
      z <- append(z, lapply(i, fpar))
    }
  }
  class(z) <- c("block_list", "block")
  z
}

#' @export
to_wml.block_list <- function(x, add_ns = FALSE, ...) {
  out <- character(length(x))
  for (i in seq_along(x)) {
    out[i] <- to_wml(x[[i]], add_ns = add_ns)
  }

  paste0(out, collapse = "")
}

#' @export
to_pml.block_list <- function(x, add_ns = FALSE, ...) {
  pars <- vapply(x, to_pml, character(1))
  pars <- paste0(pars, collapse = "")
  pars
}

#' @export
to_html.block_list <- function(x, add_ns = FALSE, ...) {
  str <- vapply(x, to_html, NA_character_)
  paste0(str, collapse = "")
}

# list_item / block_list_items ----

#' @export
#' @title Create a list item
#' @description Wrap an [fpar()] with a hierarchy level for use
#' inside [block_list_items()].
#' @param x an [fpar()] object or a character string
#' (automatically converted to [fpar()])
#' @param level hierarchy level, integer starting at 1
#' @seealso [block_list_items()]
#' @family block functions for reporting
list_item <- function(x, level = 1L) {
  if (is.character(x)) {
    x <- fpar(x)
  }
  if (!inherits(x, "fpar")) {
    cli::cli_abort("{.arg x} must be an {.cls fpar} or a character string.")
  }
  level <- as.integer(level)
  if (level < 1L) {
    cli::cli_abort("{.arg level} must be >= 1.")
  }
  z <- list(fpar = x, level = level)
  class(z) <- "list_item"
  z
}

#' @export
#' @title List of items for Word and PowerPoint
#' @description Create a bullet or numbered list from [list_item()]
#' elements. Supports rich text via [fpar()] and multi-level nesting.
#' Works in both Word and PowerPoint documents.
#' @param ... [list_item()] objects
#' @param list_type `"bullet"` for an unordered list or `"decimal"`
#' for a numbered list
#' @examples
#' items <- block_list_items(
#'   list_item(fpar(
#'     ftext("Item 1", fp_text(color = "red"))
#'   ), level = 1),
#'   list_item(fpar("Sub-item"), level = 2),
#'   list_item(fpar("Item 2"), level = 1),
#'   list_type = "bullet"
#' )
#' items
#' @seealso [list_item()], [body_add()], [ph_with()]
#' @family block functions for reporting
block_list_items <- function(..., list_type = "bullet") {
  items <- list(...)
  for (i in seq_along(items)) {
    if (!inherits(items[[i]], "list_item")) {
      cli::cli_abort("Element {i} is not a {.cls list_item}.")
    }
  }
  list_type <- match.arg(list_type, c("bullet", "decimal"))
  z <- list(
    items = items,
    list_type = list_type,
    list_uid = uuid_generate()
  )
  class(z) <- c("block_list_items", "block")
  z
}

#' @export
#' @noRd
print.block_list_items <- function(x, ...) {
  type_label <- if (x$list_type == "bullet") "Bullet" else "Numbered"
  cat(sprintf("%s list (%d items):\n", type_label, length(x$items)))
  for (i in seq_along(x$items)) {
    item <- x$items[[i]]
    indent <- paste(rep("  ", item$level), collapse = "")
    prefix <- if (x$list_type == "bullet") "-" else paste0(i, ".")
    txt <- vapply(
      item$fpar$chunks,
      function(ch) {
        if (is.character(ch)) {
          ch
        } else if (!is.null(ch$value)) {
          ch$value
        } else {
          "..."
        }
      },
      character(1L)
    )
    cat(sprintf("%s%s %s\n", indent, prefix, paste(txt, collapse = "")))
  }
  invisible(x)
}

#' @export
to_wml.block_list_items <- function(x, add_ns = FALSE, ...) {
  marker <- sprintf("officer-list-%s-%s", x$list_type, x$list_uid)
  out <- character(length(x$items))
  for (i in seq_along(x$items)) {
    item <- x$items[[i]]
    ilvl <- item$level - 1L
    num_pr <- sprintf(
      "<w:numPr><w:ilvl w:val=\"%d\"/><w:numId w:val=\"%s\"/></w:numPr>",
      ilvl,
      marker
    )
    wml <- to_wml(item$fpar, add_ns = add_ns, style_id = NULL)
    # remove default w:ind so numbering controls indentation
    wml <- sub(
      "<w:ind w:left=\"0\" w:right=\"0\"[^/]*/>",
      "",
      wml
    )
    # inject numPr into pPr
    if (grepl("<w:pPr>", wml, fixed = TRUE)) {
      wml <- sub("<w:pPr>", paste0("<w:pPr>", num_pr), wml, fixed = TRUE)
    } else if (grepl("<w:pPr/>", wml, fixed = TRUE)) {
      wml <- sub(
        "<w:pPr/>",
        paste0("<w:pPr>", num_pr, "</w:pPr>"),
        wml,
        fixed = TRUE
      )
    } else {
      # no pPr at all, add after opening <w:p> tag
      wml <- sub("(<w:p[^>]*>)", paste0("\\1<w:pPr>", num_pr, "</w:pPr>"), wml)
    }
    out[i] <- wml
  }
  paste0(out, collapse = "")
}

#' @export
to_pml.block_list_items <- function(x, add_ns = FALSE, ...) {
  out <- character(length(x$items))
  for (i in seq_along(x$items)) {
    item <- x$items[[i]]
    lvl <- item$level - 1L
    pml <- to_pml(item$fpar, add_ns = add_ns)

    # build bullet/number element
    if (x$list_type == "bullet") {
      bu_elem <- "<a:buChar char=\"&#x2022;\"/>"
    } else {
      bu_elem <- "<a:buAutoNum type=\"arabicPeriod\"/>"
    }

    # remove buNone (fpar default) so our bullet/number takes effect
    pml <- sub("<a:buNone/>", "", pml, fixed = TRUE)
    # remove marL="0" so indentation works naturally
    pml <- sub(" marL=\"0\"", "", pml, fixed = TRUE)

    # inject lvl and bullet into pPr
    lvl_attr <- if (lvl > 0) sprintf(" lvl=\"%d\"", lvl) else ""
    if (grepl("<a:pPr/>", pml, fixed = TRUE)) {
      pml <- sub(
        "<a:pPr/>",
        sprintf("<a:pPr%s>%s</a:pPr>", lvl_attr, bu_elem),
        pml,
        fixed = TRUE
      )
    } else if (grepl("<a:pPr", pml, fixed = TRUE)) {
      # pPr may have attributes like algn="l" marR="0"
      pml <- sub(
        "<a:pPr([^>]*)>",
        sprintf("<a:pPr\\1%s>%s", lvl_attr, bu_elem),
        pml
      )
    } else {
      pml <- sub(
        "(<a:p[^>]*>)",
        sprintf("\\1<a:pPr%s>%s</a:pPr>", lvl_attr, bu_elem),
        pml
      )
    }
    out[i] <- pml
  }
  paste0(out, collapse = "")
}

# unordered list ----
#' @export
#' @title Unordered list
#' @description unordered list of text for PowerPoint
#' presentations. Each text is associated with
#' a hierarchy level.
#'
#' Consider using [block_list_items()] instead, which supports
#' rich text via [fpar()], works in both Word and PowerPoint,
#' and supports numbered lists.
#' @param str_list list of strings to be included in the object
#' @param level_list list of levels for hierarchy structure. Use
#' 0 for 'no bullet', 1 for level 1, 2 for level 2 and so on.
#' @param style text style, a `fp_text` object list or a
#' single `fp_text` objects. Use `fp_text(font.size = 0, ...)` to
#' inherit from default sizes of the presentation.
#' @examples
#' unordered_list(
#'   level_list = c(1, 2, 2, 3, 3, 1),
#'   str_list = c("Level1", "Level2", "Level2", "Level3", "Level3", "Level1"),
#'   style = fp_text(color = "red", font.size = 0)
#' )
#'
#' unordered_list(
#'   level_list = c(1, 2, 1),
#'   str_list = c("Level1", "Level2", "Level1"),
#'   style = list(
#'     fp_text(color = "red", font.size = 0),
#'     fp_text(color = "pink", font.size = 0),
#'     fp_text(color = "orange", font.size = 0)
#'   )
#' )
#' @seealso [ph_with()]
#' @family block functions for reporting
unordered_list <- function(
  str_list = character(0),
  level_list = integer(0),
  style = NULL
) {
  if (!is.character(str_list)) {
    cli::cli_abort(c(
      "Incorrect input for {.arg str_list}",
      "x" = "Expected a character vector but got {.obj_type_friendly {str_list}}"
    ))
  }
  if (!is.numeric(level_list)) {
    cli::cli_abort(c(
      "Incorrect input for {.arg level_list}",
      "x" = "Expected a numeric vector but got {.obj_type_friendly {level_list}}"
    ))
  }

  if (length(str_list) != length(level_list) && length(str_list) > 0) {
    cli::cli_abort(c(
      "Incorrect input for {.arg level_list}",
      "x" = "{.arg str_list} holds {length(str_list)} value{?s} and {.arg level_list} {length(level_list)}.",
      "i" = "One level per item of the list, counted from 1."
    ))
  }

  if (!is.null(style)) {
    if (inherits(style, "fp_text")) {
      style <- lapply(seq_len(length(str_list)), function(x) style)
    }
  }
  x <- list(
    str = str_list,
    lvl = level_list,
    style = style
  )
  class(x) <- "unordered_list"
  x
}
#' @export
#' @noRd
print.unordered_list <- function(x, ...) {
  print(data.frame(str = x$str, lvl = x$lvl, stringsAsFactors = FALSE))
  invisible()
}

#' @export
to_pml.unordered_list <- function(x, add_ns = FALSE, ...) {
  open_tag <- ap_ns_no
  if (add_ns) {
    open_tag <- ap_ns_yes
  }
  if (!is.null(x$style)) {
    style_str <- vapply(x$style, format, character(1), type = "pml")
    style_str <- rep_len(style_str, length.out = length(x$str))
  } else {
    style_str <- rep("<a:rPr/>", length(x$str))
  }
  tmpl <- "%s<a:pPr%s>%s</a:pPr><a:r>%s<a:t>%s</a:t></a:r></a:p>"
  lvl <- sprintf(" lvl=\"%.0f\"", x$lvl - 1)
  lvl <- ifelse(x$lvl > 1, lvl, "")
  bu_none <- ifelse(x$lvl < 1, "<a:buNone/>", "")
  p <- sprintf(tmpl, open_tag, lvl, bu_none, style_str, htmlEscapeCopy(x$str))
  p <- paste(p, collapse = "")
  p
}

# plot_instr -----
#' @title Wrap plot instructions for png plotting in Powerpoint or Word
#' @description A simple wrapper to capture
#' plot instructions that will be executed and copied in a document. It produces
#' an object of class 'plot_instr' with a corresponding method [ph_with()] and
#' [body_add_plot()].
#'
#' The function enable usage of any R plot with argument `code`. Wrap your code
#' between curly bracket if more than a single expression.
#'
#' @param code plotting instructions
#' @examples
#' # plot_instr demo ----
#'
#' anyplot <- plot_instr(code = {
#'   barplot(1:5, col = 2:6)
#'   })
#'
#' doc <- read_docx()
#' doc <- body_add(doc, anyplot, width = 5, height = 4)
#' print(doc, target = tempfile(fileext = ".docx"))
#'
#'
#' doc <- read_pptx()
#' doc <- add_slide(doc, "Title and Content")
#' doc <- ph_with(
#'   doc, anyplot,
#'   location = ph_location_fullsize(),
#'   bg = "#00000066", pointsize = 12)
#' print(doc, target = tempfile(fileext = ".pptx"))
#' @export
#' @import graphics
#' @seealso [ph_with()], [body_add_plot()]
#' @family block functions for reporting
plot_instr <- function(code) {
  out <- list()
  out$code <- substitute(code)
  class(out) <- "plot_instr"
  return(out)
}

# ggplot -----

#' @export
#' @title 'ggplot' block
#' @description A simple wrapper to add a 'ggplot' object as a png in a document.
#' It produces an object of class 'block_gg' with a corresponding method [to_wml()]
#' that can be used to convert the object to a WordML string.
#' @param value 'ggplot' object
#' @param fp_p paragraph formatting properties, see [fp_par()]
#' @param width,height image size in units expressed by the unit argument.
#' Defaults to "in"ches.
#' @param res resolution of the png image in ppi
#' @param scale Multiplicative scaling factor, same as in ggsave
#' @param unit One of the following units in which the width and height
#' arguments are expressed: "in", "cm" or "mm".
#' @family block functions for reporting
#' @examples
#' library(officer)
#' if (require("ggplot2")) {
#'   set.seed(2)
#'   doc <- read_docx()
#'
#'   z <- body_append_start_context(doc)
#'
#'   for (i in seq_len(3)) {
#'     df <- data.frame(x = runif(10), y = runif(10))
#'     gg <- ggplot(df, aes(x = x, y = y)) + geom_point()
#'
#'     write_elements_to_context(
#'       context = z,
#'       block_gg(
#'         value = gg
#'       )
#'     )
#'   }
#'
#'   doc <- body_append_stop_context(z)
#'
#'   print(doc, target = tempfile(fileext = ".docx"))
#' }
block_gg <- function(
  value,
  fp_p = fp_par(),
  width = 6,
  height = 5,
  res = 300,
  scale = 1,
  unit = "in"
) {
  if (!inherits(value, "gg")) {
    cli::cli_abort("Argument value is not a ggplot object.")
  }

  unit <- check_unit(unit, c("in", "cm", "mm"))

  out <- list(
    gg = value,
    fp_p = fp_p,
    width = width,
    height = height,
    res = res,
    scale = scale,
    unit = unit
  )

  class(out) <- c("block_gg", "block")
  return(out)
}

#' @export
to_wml.block_gg <- function(x, add_ns = FALSE, ...) {
  file <- tempfile(fileext = ".png")
  agg_png(
    filename = file,
    width = x$width,
    height = x$height,
    units = x$unit,
    res = x$res,
    scaling = x$scale,
    background = "transparent",
    ...
  )
  tryCatch(
    {
      print(x$gg)
    },
    finally = {
      dev.off()
    }
  )
  fp <- fpar(
    external_img(
      src = file,
      width = x$width,
      height = x$height,
      unit = x$unit
    ),
    fp_p = x$fp_p
  )
  to_wml(fp, add_ns = add_ns)
}

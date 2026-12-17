#' @importFrom xml2 xml_attr<- xml_name<- xml_text<- as_list as_xml_document read_xml
#' @importFrom xml2 write_xml xml_add_child xml_add_parent xml_add_sibling xml_attr xml_attrs xml_child
#' @importFrom xml2 xml_children xml_find_all xml_find_first xml_length xml_missing xml_name xml_ns
#' @importFrom xml2 xml_path xml_remove xml_replace xml_set_attr xml_set_attrs xml_text
#' @importFrom stats setNames

read_xfrm <- function(nodeset, file, name) {
  if (length(nodeset) < 1) {
    return(data.frame(
      stringsAsFactors = FALSE,
      type = character(0),
      id = character(0),
      ph_label = character(0),
      ph = character(0),
      file = character(0),
      offx = integer(0),
      offy = integer(0),
      cx = integer(0),
      cy = integer(0),
      rotation = integer(0),
      name = character(0),
      fld_id = character(0),
      fld_type = character(0)
    ))
  }

  ph <- xml_child(nodeset, "p:nvSpPr/p:nvPr/p:ph")
  type <- xml_attr(ph, "type")
  type[is.na(type)] <- "body"
  id <- xml_attr(xml_child(nodeset, "/p:cNvPr"), "id")
  label <- xml_attr(xml_child(nodeset, "/p:cNvPr"), "name")

  off <- xml_child(nodeset, "p:spPr/a:xfrm/a:off")
  ext <- xml_child(nodeset, "p:spPr/a:xfrm/a:ext")
  rot <- xml_child(nodeset, "p:spPr/a:xfrm")

  fld_id <- xml_attr(xml_child(nodeset, "/p:txBody/a:p/a:fld"), "id")
  fld_type <- xml_attr(xml_child(nodeset, "/p:txBody/a:p/a:fld"), "type")

  data.frame(
    stringsAsFactors = FALSE,
    type = type,
    id = id,
    ph_label = label,
    ph = as.character(ph),
    file = basename(file),
    offx = as.integer(xml_attr(off, "x")),
    offy = as.integer(xml_attr(off, "y")),
    cx = as.integer(xml_attr(ext, "cx")),
    cy = as.integer(xml_attr(ext, "cy")),
    rotation = as.integer(xml_attr(rot, "rot")),
    fld_id,
    fld_type,
    name = name
  )
}


fortify_master_xfrm <- function(master_xfrm) {
  master_xfrm <- as.data.frame(master_xfrm)
  has_type <- grepl("type=", master_xfrm$ph)
  master_xfrm <- master_xfrm[has_type, ]
  if (nrow(master_xfrm) > 0) {
    # see #597
    list_xfrm <- split(master_xfrm, master_xfrm$file)
    list_xfrm <- lapply(list_xfrm, function(x) {
      x[!duplicated(x$type), , drop = FALSE]
    })
    master_xfrm <- do.call("rbind", list_xfrm)
  }

  master_xfrm <- dplyr::rename(
    master_xfrm,
    offx_ref = "offx",
    offy_ref = "offy",
    cx_ref = "cx",
    cy_ref = "cy",
    fld_id_ref = "fld_id",
    fld_type_ref = "fld_type",
    master_name = "name"
  )
  master_xfrm$id <- NULL
  master_xfrm$ph <- NULL
  master_xfrm$ph_label <- NULL
  master_xfrm$rotation <- NULL

  master_xfrm
}


xfrmize <- function(slide_xfrm, master_xfrm, master_metadata) {
  masters <- data.frame(
    master_file = basename(master_metadata$filename),
    master_name = master_metadata$master_name,
    stringsAsFactors = FALSE
  )
  master_ref <- fortify_master_xfrm(master_xfrm)
  master_ref$master_name <- NULL

  x <- as.data.frame(slide_xfrm)
  # merge() and not left_join(): the order of the rows sets the order of
  # placeholders that have exactly the same position.
  x <- merge(x, masters, by = "master_file", all.x = TRUE)
  x <- merge(
    x,
    master_ref,
    by.x = c("master_file", "type"),
    by.y = c("file", "type"),
    all.x = TRUE
  )

  x$offx <- ifelse(!is.finite(x$offx), x$offx_ref, x$offx)
  x$offy <- ifelse(!is.finite(x$offy), x$offy_ref, x$offy)
  x$cx <- ifelse(!is.finite(x$cx), x$cx_ref, x$cx)
  x$cy <- ifelse(!is.finite(x$cy), x$cy_ref, x$cy)
  x$offx_ref <- NULL
  x$offy_ref <- NULL
  x$cx_ref <- NULL
  x$cy_ref <- NULL
  x$fld_id_ref <- NULL
  x$fld_type_ref <- NULL

  # intuitive sorting: top -> bottom, left -> right
  x$.i_master <- get_file_index(x$master_file)
  x$.i_layout <- get_file_index(x$file)
  x <- arrange(
    x,
    .data$.i_master,
    .data$.i_layout,
    .data$offy,
    .data$offx
  )
  x$.i_master <- NULL
  x$.i_layout <- NULL
  x <- filter(
    x,
    !(is.na(.data$offx) | is.na(.data$offy) | is.na(.data$cx) | is.na(.data$cy))
  )

  x$type_idx <- stats::ave(
    x$type,
    x$master_file,
    x$file,
    x$type,
    FUN = seq_along
  )
  x$type_idx <- as.numeric(x$type_idx) # NB: ave returns character

  x$id <- as.integer(x$id)

  rownames(x) <- NULL # prevent meaningless rownames
  x
}


read_theme_colors <- function(doc, theme) {
  nodes <- xml_find_all(doc, "//a:clrScheme/*")

  names_ <- xml_name(nodes)
  col_types_ <- xml_name(xml_children(nodes))
  vals <- xml_attr(xml_children(nodes), "val")
  last_colors_ <- xml_attr(xml_children(nodes), "lastClr")
  vals <- ifelse(
    col_types_ == "srgbClr",
    paste0("#", vals),
    paste0("#", last_colors_)
  )
  data.frame(
    stringsAsFactors = FALSE,
    name = names_,
    type = col_types_,
    value = vals,
    theme = theme
  )
}


characterise_df <- function(x) {
  names(x) <- htmlEscapeCopy(names(x))
  x <- lapply(x, function(x) {
    if (is.character(x)) {
      x
    } else if (is.factor(x)) {
      as.character(x)
    } else {
      gsub("(^ | $)+", "", format(x))
    }
  })
  data.frame(x, stringsAsFactors = FALSE, check.names = FALSE)
}


xpath_content_selector <- "*[self::p:cxnSp or self::p:sp or self::p:graphicFrame or self::p:grpSp or self::p:pic]"

as_xpath_content_sel <- function(prefix) {
  paste0(prefix, xpath_content_selector)
}


between <- function(x, left, right) {
  x >= left & x <= right
}


rbind_match_columns <- function(list_df) {
  col <- unique(unlist(lapply(list_df, colnames)))
  x <- Filter(function(x) nrow(x) > 0, list_df)

  # do.call(rbind, list()) is NULL, so every caller used to change type when
  # there was nothing to stack: a data.frame with rows, NULL without. The
  # columns are known here -- col is read from every element, those with no row
  # included -- so an empty frame carrying them is returned instead, and
  # `result$a_column` keeps answering.
  if (!length(x)) {
    if (!length(col)) {
      return(data.frame())
    }
    vide <- as.data.frame(
      stats::setNames(rep(list(logical(0)), length(col)), col),
      stringsAsFactors = FALSE
    )
    return(vide)
  }

  x <- lapply(
    x,
    function(x, col) {
      x[, setdiff(col, colnames(x))] <- NA
      x
    },
    col = col
  )
  do.call(rbind, x)
}

set_row_span <- function(row_details) {
  row_details$first[!row_details$first & !row_details$row_merge] <- TRUE
  row_details$row_merge <- NULL

  row_details <- split(row_details, row_details$cell_id)

  row_details <- mapply(
    function(dat) {
      rowspan_values_at_breaks <- rle(cumsum(dat$first))$lengths
      rowspan_pos_at_breaks <- which(dat$first)
      dat$row_span <- 0L
      dat$row_span[rowspan_pos_at_breaks] <- rowspan_values_at_breaks
      dat
    },
    row_details,
    SIMPLIFY = FALSE
  )
  row_details <- rbind_match_columns(row_details)
  row_details$first <- NULL
  row_details
}


#' @importFrom grDevices col2rgb rgb
is.color <- function(x) {
  # http://stackoverflow.com/a/13290832/3315962
  out <- vapply(
    x,
    function(x) {
      tryCatch(is.matrix(col2rgb(x)), error = function(e) FALSE)
    },
    logical(1)
  )

  nout <- names(out)
  if (!is.null(nout) && anyNA(nout)) {
    out[is.na(nout)] <- FALSE
  }

  out
}

correct_id <- function(doc, int_id) {
  all_uid <- xml_find_all(doc, "//*[@id]")
  for (z in seq_along(all_uid)) {
    if (!grepl("[^0-9]", xml_attr(all_uid[[z]], "id"))) {
      xml_attr(all_uid[[z]], "id") <- int_id
      int_id <- int_id + 1
    }
  }
  int_id
}


check_bookmark_id <- function(bkm) {
  if (!is.null(bkm)) {
    invalid_bkm <- is.character(bkm) &&
      length(bkm) == 1 &&
      nchar(bkm) > 0 &&
      grepl("[^:[:alnum:]_-]+", bkm)
    if (invalid_bkm) {
      cli::cli_abort(c(
        "Incorrect input for {.arg bkm}",
        "x" = "{.val {bkm}} holds a character a bookmark cannot hold.",
        "i" = "A bookmark holds letters, digits, {.val :}, {.val -} and {.val _}, and nothing else."
      ))
    }
  }
  bkm
}

is_windows <- function() {
  "windows" %in% .Platform$OS.type
}

is_doc_open <- function(file) {
  # The function checks if the `file` is open (a.k.a. is being edited).
  # This function is valid on Windows operating system only.
  suppressWarnings(file.exists(file) && !file.rename(from = file, to = file))
}


# Extract trailing numeric index in .xml filename
#
# Useful to for slideMaster and slideLayout .xml files.
#
# Examples:
#   files <- c("slideLayout1.xml", "slideLayout2.xml", "slideLayout10.xml")
#   get_file_index(files)
#
get_file_index <- function(file) {
  x <- sub(
    pattern = ".+?(\\d+).xml$",
    replacement = "\\1",
    x = basename(file),
    ignore.case = TRUE
  )
  as.numeric(x)
}


# Sort xml filenames by trailing numeric index
#
# Useful to for slideMaster and slideLayout xml files.
#
# Examples:
#   files <- c("slideLayout1.xml", "slideLayout2.xml", "slideLayout12.xml")
#   sort_vec_by_index(files)  # => order corresponding to trailing index
#   sort(files)           # => incorrect lexicographical ordering
#
sort_vec_by_index <- function(x) {
  indexes <- get_file_index(x)
  x[order(indexes)]
}


# Sort dataframe column by trailing index
#
# df: A dataframe
# ...: columsn to sort by, comma separated
#
# Examples:
# df <- data.frame(
#   a = paste0("file_", rep(3:1, each = 2), ".xml"),
#   b = paste0("file_", rep(3:1, 2), ".xml")
# )
# sort_dataframe_by_index(df, "a", "b")
# sort_dataframe_by_index(df, "b", "a")
#
sort_dataframe_by_index <- function(df, ...) {
  sort_columns <- c(...)
  l <- lapply(sort_columns, function(.col) {
    get_file_index(df[[.col]])
  })
  df[do.call(order, l), , drop = FALSE]
}


# rename dataframe columns
#
# Examples:
#   df_rename(mtcars, c("mpg", "cyl"), c("A", "B"))
#
df_rename <- function(df, old, new) {
  .nms <- names(df)
  .nms[match(old, .nms)] <- new
  stats::setNames(df, .nms)
}


# replacement for stopifnot() with nicer user feedback.
#
# `call` names the function to blame, as in stop_if_not_in_slide_range(): these
# helpers are called from the function the user called, so the default has to
# be its frame and not theirs. With `call = NULL`, which is what these two did,
# the console reads "Error : Incorrect input for `blocks`" instead of "Error in
# body_add_blocks(x, 3) : ...", and the name of the function is the most useful
# part of that line. A helper that calls another passes its own `call` along,
# or the blame stops at the helper.
# The way out of a class error: the function that makes such an object. A
# message that says what was expected and not how to get it leaves the reader
# to search the reference index for it.
class_faiseur <- function(class) {
  switch(
    class,
    rdocx = "officer::read_docx",
    rpptx = "officer::read_pptx",
    rxlsx = "officer::read_xlsx",
    rtf = "officer::rtf_doc",
    prop_section = "officer::prop_section",
    NULL
  )
}

class_maker <- function(class) {
  switch(
    class,
    block_list = "{.fn officer::block_list} makes one, from paragraphs.",
    page_size = "{.fn officer::page_size} makes one.",
    page_mar = "{.fn officer::page_mar} makes one.",
    section_columns = "{.fn officer::section_columns} makes one.",
    fp_text = "{.fn officer::fp_text} makes one.",
    fp_par = "{.fn officer::fp_par} makes one.",
    fp_cell = "{.fn officer::fp_cell} makes one.",
    fp_border = "{.fn officer::fp_border} makes one.",
    fp_tabs = "{.fn officer::fp_tabs} makes one, from {.fn officer::fp_tab} values.",
    sp_lineend = "{.fn officer::sp_lineend} makes one.",
    prop_section = "{.fn officer::prop_section} makes one.",
    rdocx = "{.fn officer::read_docx} makes one.",
    rpptx = "{.fn officer::read_pptx} makes one.",
    rxlsx = "{.fn officer::read_xlsx} makes one.",
    rtf = "{.fn officer::rtf_doc} makes one.",
    NULL
  )
}

stop_if_not_class <- function(
  x,
  class,
  arg = NULL,
  null_ok = FALSE,
  call = parent.frame()
) {
  if (null_ok && is.null(x)) {
    return(invisible(NULL))
  }
  check <- inherits(x, what = class)
  if (!check) {
    msg_arg <- ifelse(
      is.null(arg),
      "Incorrect input.",
      "Incorrect input for {.arg {arg}}"
    )
    cli::cli_abort(
      c(
        msg_arg,
        "x" = if (null_ok) {
          "Expected {.code NULL} or {.cls {class}} but got {.cls {class(x)[1]}}"
        } else {
          "Expected {.cls {class}} but got {.cls {class(x)[1]}}"
        },
        "i" = class_maker(class)
      ),
      call = call
    )
  }
}

# "must be one of a, b, c" was written three ways in this package: here, in
# check_unit() and in check_set_choice(), none of them showing what was
# received next to what is allowed.
stop_not_a_choice <- function(value, choices, arg, call = parent.frame()) {
  cli::cli_abort(
    c(
      "Incorrect input for {.arg {arg}}",
      "x" = if (is.character(value) && length(value) == 1) {
        "{.val {value}} is not one of {.or {.val {choices}}}."
      } else {
        "Expected a single string but got {.obj_type_friendly {value}}."
      },
      "i" = if (!(is.character(value) && length(value) == 1)) {
        "One of {.or {.val {choices}}}."
      }
    ),
    call = call
  )
}


stop_if_not_rpptx <- function(x, arg = NULL, call = parent.frame()) {
  stop_if_not_class(x, "rpptx", arg, call = call)
}


# The type and the length are told apart on purpose: `{.obj_type_friendly}`
# calls c("a", "b") "a character vector", which is true and says nothing about
# why it was refused. A caller who passed two strings is told that it was two.
stop_if_not_scalar_character <- function(x, arg = NULL, call = parent.frame()) {
  if (is_scalar_character(x)) {
    return(invisible(NULL))
  }
  msg_arg <- ifelse(
    is.null(arg),
    "Incorrect input.",
    "Incorrect input for {.arg {arg}}"
  )
  reason <- if (is.character(x)) {
    "Expected a single string but got {length(x)} of them"
  } else {
    "Expected a single string but got {.obj_type_friendly {x}}"
  }
  cli::cli_abort(c(msg_arg, "x" = reason), call = call)
}


stop_if_not_scalar_logical <- function(x, arg = NULL, call = parent.frame()) {
  if (is_scalar_logical(x)) {
    return(invisible(NULL))
  }
  msg_arg <- ifelse(
    is.null(arg),
    "Incorrect input.",
    "Incorrect input for {.arg {arg}}"
  )
  reason <- if (is.logical(x)) {
    "Expected {.code TRUE} or {.code FALSE} but got {length(x)} values"
  } else {
    "Expected {.code TRUE} or {.code FALSE} but got {.obj_type_friendly {x}}"
  }
  cli::cli_abort(c(msg_arg, "x" = reason), call = call)
}


# "could not find file 'x'" was written in read_docx() and read_pptx(), and
# neither said what the extension was expected to be -- the commonest mistake
# being to hand one function the other's file.
stop_if_file_missing <- function(path, what, call = parent.frame()) {
  # Shape before value: with two paths the `||` below sees two logicals and R
  # raises "'length = 2' in coercion to 'logical(1)'", which says nothing about
  # what was expected. NULL stays allowed -- it means "the default template".
  if (!is.null(path)) {
    stop_if_not_scalar_character(path, "path", call = call)
  }

  if (is.null(path) || file.exists(path)) {
    return(invisible(NULL))
  }
  cli::cli_abort(
    c(
      "Cannot find file {.file {path}}.",
      "i" = "A {.val {what}} file is expected; {.code NULL} starts from the default template."
    ),
    call = call
  )
}

# is_color() in formatting_properties.R does this with substitute(); these two
# sites wrote the sentence out instead, and said nothing of the value refused.
stop_if_not_color <- function(x, arg = NULL, call = parent.frame()) {
  if (is.null(x) || is.color(x)) {
    return(invisible(NULL))
  }
  msg_arg <- ifelse(
    is.null(arg),
    "Incorrect input.",
    "Incorrect input for {.arg {arg}}"
  )
  cli::cli_abort(
    c(
      msg_arg,
      "x" = "{.val {x}} is not a colour.",
      "i" = "A name from {.fn grDevices::colors}, or {.val #RRGGBB}, or {.code NULL} for none."
    ),
    call = call
  )
}

# "`style_id` should only contain '-', numbers and ascii characters." was
# written at both sites that check it, and "ascii characters" is wider than
# what the pattern accepts -- a space is ascii and is refused.
check_style_id <- function(style_id, call = parent.frame()) {
  bad <- unlist(regmatches(style_id, gregexpr("[^a-zA-Z0-9-]", style_id)))
  if (!length(bad)) {
    return(invisible(NULL))
  }
  cli::cli_abort(
    c(
      "Incorrect input for {.arg style_id}",
      "x" = "{.val {style_id}} contains {.val {unique(bad)}}.",
      "i" = "Only letters, digits and {.val -} are allowed; Word reads the id, not the name."
    ),
    call = call
  )
}


# Two conditions, two messages. Both said "`additional_ns` must be a named
# character vector." and the caller could not tell which half it had got wrong:
# a vector of the wrong type, or the right type without names.
check_additional_ns <- function(x, call = parent.frame()) {
  if (!is.character(x)) {
    cli::cli_abort(
      c(
        "Incorrect input for {.arg additional_ns}",
        "x" = "Expected a character vector but got {.obj_type_friendly {x}}",
        "i" = "One namespace per element, named by its prefix: {.code c(w = \"http://\u2026\")}."
      ),
      call = call
    )
  }
  if (length(x) > 0 && is.null(names(x))) {
    cli::cli_abort(
      c(
        "Incorrect input for {.arg additional_ns}",
        "x" = "The vector has no names, so no prefix is attached to {.val {x}}.",
        "i" = "Name each element by its prefix: {.code c(w = \"http://\u2026\")}."
      ),
      call = call
    )
  }
  invisible(NULL)
}


# Four functions tested `length(x) < 1` and said "Presentation contains no
# slide." with no way out named. add_slide() is the way out.
stop_if_no_slide <- function(x, call = parent.frame()) {
  if (length(x) > 0) {
    return(invisible(NULL))
  }
  cli::cli_abort(
    c(
      "This presentation has no slide.",
      "i" = "{.fn officer::add_slide} adds one, and {.fn officer::layout_summary} lists the layouts it can use."
    ),
    call = call
  )
}


# Find a bookmark or say which ones there are.
#
# Written once rather than twice: "cannot find bookmark 'x'" was the message at
# both sites that raise, and neither said how to see the bookmarks a document
# holds. xml_replace_text_at_bkm() keeps its own search, since a missing
# bookmark is ordinary there -- it returns FALSE for headers and footers that
# do not carry one.
#
# Returns the node, so that the caller does not search twice.
bookmark_start_or_stop <- function(node, name, call = parent.frame()) {
  found <- xml_find_first(
    node,
    sprintf("/descendant::w:bookmarkStart[@w:name='%s']", name)
  )
  if (!inherits(found, "xml_missing")) {
    return(found)
  }
  available <- setdiff(
    xml_attr(
      xml_find_all(node, "/descendant::w:bookmarkStart[@w:name]"),
      "name"
    ),
    "_GoBack"
  )
  what_there_is <- if (length(available)) {
    "It holds: {.val {available}}."
  } else {
    "It holds no bookmark."
  }
  cli::cli_abort(
    c(
      "Cannot find bookmark {.val {name}}.",
      "x" = what_there_is,
      "i" = "{.fn officer::docx_bookmarks} lists them, {.fn officer::body_bookmark} adds one."
    ),
    call = call
  )
}


stop_if_not_integerish <- function(x, arg = NULL, call = parent.frame()) {
  check <- is_integerish(x)
  if (!check) {
    msg_arg <- ifelse(
      is.null(arg),
      "Incorrect input.",
      "Incorrect input for {.arg {arg}}"
    )
    cli::cli_abort(
      c(
        msg_arg,
        "x" = "Expected integerish values but got {.cls {class(x)[1]}}"
      ),
      call = call
    )
  }
}


#' Ensure valid slide indexes
#'
#' @param x An `rpptx` object.
#' @param idx Slide indexes.
#' @param arg Name of argument to use in error message (optional).
#' @param call Environment to display in error message. Defaults to caller env.
#'   Set `NULL` to suppress (see [cli::cli_abort]).
#' @keywords internal
stop_if_not_in_slide_range <- function(
  x,
  idx,
  arg = NULL,
  call = parent.frame()
) {
  stop_if_not_rpptx(x, call = call)
  stop_if_not_integerish(idx, call = call)

  n_slides <- length(x)
  idx_available <- seq_len(n_slides)
  idx_outside <- setdiff(idx, idx_available)
  n_outside <- length(idx_outside)

  if (n_outside == 0) {
    return(invisible(NULL))
  }
  argname <- ifelse(is.null(arg), "", "of {.arg {arg}} ")
  part_1 <- paste0(
    "{n_outside} index{?es} ",
    argname,
    "outside slide range: {.val {idx_outside}}"
  )
  part_2 <- ifelse(
    n_slides == 0,
    "Presentation has no slides!",
    "Slide indexes must be in the range [{min(idx_available)}..{max(idx_available)}]"
  )
  cli::cli_abort(c(part_1, "x" = part_2), call = call)
}


check_unit <- function(
  unit,
  choices,
  several.ok = FALSE,
  call = parent.frame()
) {
  if (!several.ok && length(unit) != 1) {
    cli::cli_abort(
      c(
        "{.arg unit} is not length 1.",
        "x" = "{.arg unit} must be {.emph a string}."
      ),
      call = call
    )
  }
  if (!all(unit %in% choices)) {
    cli::cli_abort(
      c(
        "{.arg unit} should be one of {.or {.val {choices}}}.",
        "x" = "{.arg unit} was {.val {setdiff(unit, choices)}}."
      ),
      call = call
    )
  }

  unit
}


#' Update a vector or list of named defaults values
#'
#' Helper to update named default values. Takes care of most common cases and
#' returns sensible error messages.
#'
#' @param x A (named) vector or list to update the default values with.
#' @param default A *named* vector or list with default values.
#' @param argname Name of the arg. Used in error message, defaults to `"x"`.
#' @param default_if_null Returns defaults values if `x` is `NULL`? (default is `TRUE`)
#' @param partial Enable partial name matching= (default `TRUE`).
#' @param as_list Return a list (default `TRUE`) or a named vector?
#' @return List of update default values.
#' @noRd
#' @examples
#' defaults <- c(aa = 1, bb = 2, cc = 3)
#' update_named_defaults(c(a = 99, b = 0), defaults) # partial name match
#' update_named_defaults(c(a = 99, b = 0), defaults, as_list = FALSE) # return as vector
#' update_named_defaults(3:1, defaults) # match by position
#' update_named_defaults(2, defaults)
#' update_named_defaults(NULL, defaults, default_if_null = TRUE)
#'
update_named_defaults <- function(
  x,
  default,
  argname = "x",
  default_if_null = TRUE,
  partial = TRUE,
  as_list = TRUE
) {
  if (default_if_null && is.null(x)) {
    res <- as.list(default)
    if (!as_list) {
      res <- unlist(res)
    }
    return(res)
  }

  x <- as.list(x)
  default <- as.list(default)

  if (!is_named(default)) {
    cli::cli_abort(
      c(
        "Some default vector elements have no names",
        "x" = "{.arg default} must be a named vector"
      ),
      call = NULL
    )
  }
  x <- as.list(x)
  len_x <- length(x)
  len_default <- length(default)
  names_default <- names(default)
  if (len_x > len_default) {
    cli::cli_abort(
      c(
        "Length of {.arg {argname}} ({.val {len_x}}) exceeds length of {.arg default} ({.val {len_default}})",
        "x" = "Length of {.arg x} must be smaller or equal to the length of {.arg default}"
      ),
      call = NULL
    )
  }

  # unnamed case => convert to named case
  if (!is_named(x)) {
    if (len_x == 1) {
      x <- rep(x, len_default)
      len_x <- length(x)
    }
    if (len_x != len_default) {
      cli::cli_abort(
        c(
          "{.arg {argname}} has incorrect length ({len_x})",
          "x" = "If {.arg {argname}} has no names, it must be length 1 or the length of {.arg default} ({len_default})"
        ),
        call = NULL
      )
    }
    names(x) <- names_default
  }

  # named case
  if (partial) {
    # => partial name matching
    matched <- pmatch(names(x), names_default, duplicates.ok = TRUE)
  } else {
    # exact name matching
    matched <- match(names(x), names_default, nomatch = NA)
  }
  nms_new <- ifelse(is.na(matched), NA, names_default[matched])
  i_na <- is.na(nms_new)

  if (any(i_na)) {
    msg_partial <- ifelse(
      partial,
      "Partial name matching is supported",
      "Partial name matching is not enabled"
    )
    cli::cli_abort(
      c(
        "Found {sum(i_na)} unknown name{?s} in {.arg {argname}}: {.val {names(x)[i_na]}}",
        "x" = "{.arg {argname}} understands {.val {names_default}}",
        "i" = cli::col_silver(msg_partial)
      ),
      call = NULL
    )
  }
  # duplicate position
  ii_dupes <- duplicated(nms_new)
  if (any(ii_dupes)) {
    cli::cli_abort(
      c(
        "Duplicate entries in {.arg location}: {.val {unique(nms_new[ii_dupes])}}",
        "x" = "Each name in {.arg location} must be unique",
        "i" = cli::col_silver("Partial name matching is supported")
      ),
      call = NULL
    )
  }
  x <- setNames(x, nms_new)
  res <- utils::modifyList(x = default, val = as.list(x), keep.null = TRUE)
  if (!as_list) {
    res <- unlist(res)
  }
  res
}


# htmlEscapeCopy ----

htmlEscapeCopy <- local({
  .htmlSpecials <- list(
    `&` = '&amp;',
    `<` = '&lt;',
    `>` = '&gt;'
  )
  .htmlSpecialsPattern <- paste(names(.htmlSpecials), collapse = '|')
  .htmlSpecialsAttrib <- c(
    .htmlSpecials,
    `'` = '&#39;',
    `"` = '&quot;',
    `\r` = '&#13;',
    `\n` = '&#10;'
  )
  .htmlSpecialsPatternAttrib <- paste(
    names(.htmlSpecialsAttrib),
    collapse = '|'
  )
  function(text, attribute = FALSE) {
    pattern <- if (attribute) {
      .htmlSpecialsPatternAttrib
    } else {
      .htmlSpecialsPattern
    }
    text <- enc2utf8(as.character(text))
    # Short circuit in the common case that there's nothing to escape
    if (!any(grepl(pattern, text, useBytes = TRUE))) {
      return(text)
    }
    specials <- if (attribute) {
      .htmlSpecialsAttrib
    } else {
      .htmlSpecials
    }
    for (chr in names(specials)) {
      text <- gsub(chr, specials[[chr]], text, fixed = TRUE, useBytes = TRUE)
    }
    Encoding(text) <- "UTF-8"
    return(text)
  }
})


# metric units -----------------------------------------------
#
cm_to_inches <- function(x) {
  x / 2.54
}

mm_to_inches <- function(x) {
  x / 25.4
}

convin <- function(unit, x) {
  unit <- match.arg(unit, choices = c("in", "cm", "mm"), several.ok = FALSE)
  if (!identical("in", unit)) {
    x <- do.call(paste0(unit, "_to_inches"), list(x = x))
  }
  x
}


# from rlang pkg  ------------------------------------------

is_named <- function(x) {
  nms <- names(x)
  if (is.null(nms)) {
    return(FALSE)
  }
  if (any(detect_void_name(nms))) {
    return(FALSE)
  }
  TRUE
}


detect_void_name <- function(x) {
  x == "" | is.na(x)
}


# is_integerish(1)
# is_integerish(1.0)
# is_integerish(c(1.0, 2.0))
is_integerish <- function(x) {
  ii <- all(is.numeric(x) | is.integer(x))
  jj <- all(x == as.integer(x))
  ii && jj
}


# coalesce for R
`%||%` <- function(l, r) {
  if (is.null(l)) r else l
}


# file ops  ------------------------------------------

#' Opens a file locally
#'
#' Opening a file locally requires a compatible application to be installed
#' (e.g., MS Office or LibreOffice for .pptx or .docx files).
#'
#' @details
#' *NB:* Function is a small wrapper around [utils::browseURL()] to have a more
#' suitable function name.
#'
#' @param path File path.
#' @export
#' @examples
#' x <- read_pptx()
#' x <- add_slide(x, "Title Slide", ctrTitle = "My Title")
#' file <- print(x, tempfile(fileext = ".pptx"))
#' \dontrun{
#' open_file(file)}
open_file <- function(path) {
  path <- normalizePath(path, winslash = "/", mustWork = TRUE)
  utils::browseURL(path)
}

stop_no_such_style <- function(
  manquants,
  dispo,
  quoi = "style",
  call = parent.frame()
) {
  trop <- length(dispo) > 12
  montre <- if (trop) dispo[seq_len(12)] else dispo
  # Built here, not with cli's {?s}: every vector interpolation resets cli's
  # quantity, and {quoi} is of length one, so {?s} would always read 1.
  mot <- if (length(manquants) > 1) paste0(quoi, "s") else quoi
  cli::cli_abort(
    c(
      "Unknown {mot}: {.val {manquants}}.",
      "i" = if (!length(dispo)) {
        "The document holds no {quoi} at all."
      } else if (trop) {
        "It holds {length(dispo)}, among them {.val {montre}}."
      } else {
        "It holds {.val {montre}}."
      },
      "i" = "{.fn officer::styles_info} lists them, with their type."
    ),
    call = call
  )
}

# "x should be a rpptx or a rdocx or a rxlsx object" said neither what x was
# nor which function makes one. stop_if_not_class() covers a single class;
# these accept three.
stop_not_a_document <- function(x, classes, arg = "x", call = parent.frame()) {
  cli::cli_abort(
    c(
      "Incorrect input for {.arg {arg}}",
      "x" = "Expected {.or {.cls {classes}}} but got {.obj_type_friendly {x}}.",
      "i" = {
        faiseurs <- unlist(lapply(classes, class_faiseur))
        if (length(faiseurs)) {
          "{.fn {faiseurs}} make{?s/} one."
        }
      }
    ),
    call = call
  )
}

# The same message in two places of docx_replace.R, saying what was not found
# rather than what is wrong with the bookmark that was.
stop_bookmark_not_in_one_paragraph <- function(
  bookmark,
  call = parent.frame()
) {
  cli::cli_abort(
    c(
      "Cannot use bookmark {.val {bookmark}} here.",
      "x" = "It starts in one paragraph and ends in another.",
      "i" = "Replacing text or an image needs a bookmark inside a single paragraph.",
      "i" = "In Word, select the text within one paragraph before adding it."
    ),
    call = call
  )
}


# A layout or a master the presentation does not know. Says what it holds, so
# that a misspelling is visible, and bounds the list: a template may carry
# dozens of layouts.
stop_no_such_layout <- function(
  x,
  connus,
  quoi = "layout",
  call = parent.frame()
) {
  trop <- length(connus) > 12
  montre <- if (trop) connus[seq_len(12)] else connus
  cli::cli_abort(
    c(
      "Unknown {quoi}: {.val {x}}.",
      "i" = if (!length(connus)) {
        "This presentation holds no {quoi} at all."
      } else if (trop) {
        "It holds {length(connus)}, among them {.val {montre}}."
      } else {
        "It holds {.val {montre}}."
      },
      "i" = "{.fn officer::layout_summary} lists them, with their master."
    ),
    call = call
  )
}

# A LaTeX, PDF or beamer output has no reference document: pandoc reads
# --reference-doc for docx, pptx and odt only, and a LaTeX output takes its
# styling from a template. Said in one place because two reach it: the branch
# that detects the format, and an explicit format argument.
stop_no_reference_for_latex <- function(
  format = "latex",
  call = parent.frame()
) {
  cli::cli_abort(
    c(
      "No reference document for a {format} output.",
      "x" = "A {format} output takes its styling from a template.",
      "i" = "Pandoc reads {.code --reference-doc} for {.or {.val {c('docx', 'pptx')}}} only.",
      "i" = "In YAML, name a template: {.code pdf_document(template = ...)}."
    ),
    call = call
  )
}

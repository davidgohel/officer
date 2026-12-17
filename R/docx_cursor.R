#' @export
#' @rdname cursor
#' @title Set cursor in a 'Word' document
#' @description A set of functions is available to manipulate
#' the position of a virtual cursor. This cursor will be used when
#' inserting, deleting or updating elements in the document.
#' @section cursor_begin:
#' Set the cursor at the beginning of the document, on the first element
#' of the document (usually a paragraph or a table).
#' @param x a docx device
#' @example inst/examples/example_cursor.R
cursor_begin <- function(x) {
  if (length(x$officer_cursor$nodes_names) > 0L) {
    x$officer_cursor$which <- 1L
  } else {
    x$officer_cursor$which <- 0L
  }
  x
}

#' @rdname cursor
#' @param id bookmark id
#' @section cursor_bookmark:
#' Set the cursor at a bookmark that has previously been set.
#' @export
cursor_bookmark <- function(x, id) {
  bm_start <- bookmark_start_or_stop(x$doc_obj$get(), id)

  bm_id <- xml_attr(bm_start, "id")

  nodes_with_text <- xml_find_all(
    x$doc_obj$get(),
    "/w:document/w:body/*|/w:ftr/*|/w:hdr/*"
  )
  test_start <- sapply(nodes_with_text, function(node) {
    expr <- sprintf("/descendant::w:bookmarkStart[@w:id='%s']", bm_id)
    match_node <- xml_child(node, expr)
    !inherits(match_node, "xml_missing")
  })
  if (!any(test_start)) {
    cli::cli_abort(
      c(
        "The cursor cannot reach bookmark {.val {id}}.",
        "x" = "It exists, but not in a paragraph or a table of the body, a header or a footer.",
        "i" = "{.fn officer::body_replace_text_at_bkm} works on a bookmark wherever it is."
      )
    )
  }

  test_end <- sapply(nodes_with_text, function(node) {
    expr <- sprintf("/descendant::w:bookmarkEnd[@w:id='%s']", bm_id)
    match_node <- xml_child(node, expr)
    !inherits(match_node, "xml_missing")
  })

  on_same_par <- test_start == test_end
  if (!all(on_same_par)) {
    cli::cli_abort(
      c(
        "The cursor cannot be set on bookmark {.val {id}}.",
        "x" = "It starts in one paragraph and ends in another, and the cursor is set on a single element.",
        "i" = "Select the text inside one paragraph in Word and bookmark that, or use {.fn officer::body_replace_text_at_bkm}, which does not move the cursor."
      )
    )
  }

  x$officer_cursor$which <- which(test_start)[1]

  x
}

#' @export
#' @rdname cursor
#' @section cursor_end:
#' Set the cursor at the end of the document, on the last element
#' of the document.
cursor_end <- function(x) {
  x$officer_cursor$which <- length(x$officer_cursor$nodes_names)
  x
}

#' @export
#' @rdname cursor
#' @param index element index in the document
#' @section cursor_reach_index:
#' Set the cursor at a specific index position in the document.
cursor_reach_index <- function(x, index) {
  l_ <- length(x$officer_cursor$nodes_names)
  if (l_ < 1) {
    cli::cli_abort(
      c(
        "The document holds no element, so the cursor has nowhere to go.",
        "i" = "Add content first, with {.fn officer::body_add_par} for example."
      )
    )
  }
  if (!is.numeric(index) || length(index) != 1) {
    cli::cli_abort(
      c(
        "Incorrect input for {.arg index}",
        "x" = "Expected a single number but got {.obj_type_friendly {index}}."
      )
    )
  }
  if (!between(index, 1, l_)) {
    cli::cli_abort(
      c(
        "Incorrect input for {.arg index}",
        "x" = "{.arg index} is {.val {index}}, and the document holds {l_} element{?s}.",
        "i" = "An index runs from 1 to {l_}; {.fn officer::docx_summary} lists what is there."
      )
    )
  }
  x$officer_cursor$which <- index
  x
}

#' @export
#' @rdname cursor
#' @param keyword keyword to look for as a regular expression
#' @param fixed logical. If TRUE, pattern is a string to be matched as is.
#' @section cursor_reach:
#' Set the cursor on the first element of the document
#' that contains text specified in argument `keyword`.
#' The argument `keyword` is a regexpr pattern.
cursor_reach <- function(x, keyword, fixed = FALSE) {
  nodes_with_text <- xml_find_all(
    x$doc_obj$get(),
    "/w:document/w:body/*|/w:ftr/*|/w:hdr/*"
  )

  if (length(nodes_with_text) < 1) {
    cli::cli_abort(c(
      "This document has no text to search.",
      "i" = "{.fn officer::body_add_par} adds a paragraph."
    ))
  }

  text_ <- xml_text(nodes_with_text)
  test_ <- grepl(pattern = keyword, x = text_, fixed = fixed)
  if (!any(test_)) {
    cli::cli_abort("Cannot find {.val {keyword}} in this document.")
  }
  x$officer_cursor$which <- which(test_)[1]
  x
}

#' @export
#' @rdname cursor
#' @param keyword keyword to look for as a regular expression
#' @section cursor_reach_test:
#' Test if an expression has a match in the document
#' that contains text specified in argument `keyword`.
#' The argument `keyword` is a regexpr pattern.
cursor_reach_test <- function(x, keyword) {
  nodes_with_text <- xml_find_all(
    x$doc_obj$get(),
    "/w:document/w:body/*|/w:ftr/*|/w:hdr/*"
  )

  if (length(nodes_with_text) < 1) {
    cli::cli_abort(c(
      "This document has no text to search.",
      "i" = "{.fn officer::body_add_par} adds a paragraph."
    ))
  }

  text_ <- xml_text(nodes_with_text)
  test_ <- grepl(pattern = keyword, x = text_)
  any(test_)
}

#' @export
#' @rdname cursor
#' @section cursor_forward:
#' Move the cursor forward, it increments the cursor in the document.
cursor_forward <- function(x) {
  x$officer_cursor$which <- min(c(
    length(x$officer_cursor$nodes_names),
    x$officer_cursor$which + 1L
  ))
  x
}

#' @export
#' @rdname cursor
#' @section cursor_backward:
#' Move the cursor backward, it decrements the cursor in the document.
cursor_backward <- function(x) {
  x$officer_cursor$which <- max(c(0L, x$officer_cursor$which - 1L))
  x
}

# officer docx cursor ----
officer_cursor <- function(node) {
  nodes <- xml_find_all(node, "/w:document/w:body/*")
  nodes_names <- xml_name(nodes)
  nodes_names <- nodes_names[!nodes_names %in% "sectPr"]
  x <- list(
    nodes_names = nodes_names,
    which = length(nodes_names)
  )
  class(x) <- "officer_cursor"
  x
}


#' @export
as.character.officer_cursor <- function(x, ...) {
  if (length(x$nodes_names) < 1) {
    return(NA_character_)
  }
  paste0("/w:document/w:body/*[", x$which, "]")
}

## xml on cursor ----

# The namespaces are passed explicitly. When `ns` is missing, xml2 calls
# `xml_ns()` for every query: it walks the whole document to collect namespace
# declarations and does not deduplicate them, so the cost grows with the number
# of declarations in the tree. Each block inserted by `body_add_*()` adds five
# of them (four written by `to_wml(add_ns = TRUE)`, plus one for the `xml:`
# prefix of `xml:space`, materialised by `xmlCopyNode()` and not serialised),
# which is what makes `body_add_*()` slow down as the document grows (#738).
# XPath binds prefixes to URIs, so the query holds whatever prefix the document
# itself uses for the WordprocessingML namespace.
ns_wml_main <- c(
  w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
)

ooxml_on_cursor <- function(x, node) {
  if (length(x$nodes_names) < 1) {
    return(NULL)
  }
  node <- xml_find_first(node, as.character(x), ns = ns_wml_main)
  if (inherits(node, "xml_missing")) {
    cli::cli_abort(
      c(
        "The cursor points at no element of the document.",
        "x" = "Its position is {.val {as.character(x)}}, which matches nothing.",
        "i" = "{.fn officer::cursor_begin} and {.fn officer::cursor_end} set it again."
      )
    )
  }
  node
}


## cursor feed ----
cursor_append <- function(x, what) {
  x$nodes_names <- c(x$nodes_names, what)
  x$which <- x$which + 1L
  x
}
# `nodes_names` follows the order of the blocks of the body: the name of the
# block inserted goes to the position the block takes, not to a fixed one.
# `append()` is used for its `after = 0` case: `x[-seq_len(0)]` is empty, not
# the whole of `x`.
cursor_add_after <- function(x, what) {
  x$nodes_names <- append(x$nodes_names, what, after = x$which)
  x$which <- x$which + 1L
  x
}

cursor_add_before <- function(x, what) {
  # the cursor keeps its index, so it now names the block inserted
  x$nodes_names <- append(x$nodes_names, what, after = x$which - 1L)
  x
}
cursor_replace_nodename <- function(x, what) {
  x$nodes_names[x$which] <- what
  x
}
cursor_delete <- function(x, what) {
  # An invariant, not an argument check: the caller can do nothing about it.
  # It stays worth a message because it is reachable from `body_remove()` when
  # the cursor's list of names falls out of the order of the body, which is
  # what test-cursor-bookkeeping.R guards. "x$nodes_names[x$which] == what is
  # not TRUE" told whoever hit it nothing it could report.
  if (!identical(x$nodes_names[x$which], what)) {
    cli::cli_abort(c(
      "Internal error: the cursor does not point at the block being removed.",
      "x" = "The cursor says {.val {x$nodes_names[x$which]}} at position {x$which}, the document says {.val {what}}.",
      "i" = "This is a bug in officer; please report it with the document at {.url https://github.com/davidgohel/officer/issues}."
    ))
  }
  x$nodes_names <- x$nodes_names[-x$which]
  if (x$which > length(x$nodes_names)) {
    x$which <- x$which - 1L
  }
  x
}

# utils ----
is_scalar_character <- function(x) {
  is.character(x) && length(x) == 1
}
is_scalar_logical <- function(x) {
  is.logical(x) && length(x) == 1
}


# functions ----

#' @export
#' @title Replace text at a bookmark location
#' @description Replace text content enclosed in a bookmark
#' with different text. A bookmark will be considered as valid if enclosing words
#' within a paragraph; i.e., a bookmark along two or more paragraphs is invalid,
#' a bookmark set on a whole paragraph is also invalid, but bookmarking few words
#' inside a paragraph is valid.
#' @param x a docx device
#' @param bookmark bookmark id
#' @param value the replacement string, of type character
#' @example inst/examples/example_body_replace_text_at_bkm.R
body_replace_text_at_bkm <- function(x, bookmark, value) {
  stop_if_not_scalar_character(value, arg = "value")
  stop_if_not_scalar_character(bookmark, arg = "bookmark")
  xml_replace_text_at_bkm(
    node = x$doc_obj$get(),
    bookmark = bookmark,
    value = value
  )
  x
}


#' @export
#' @rdname body_replace_text_at_bkm
body_replace_img_at_bkm <- function(x, bookmark, value) {
  stop_if_not_class(x, "rdocx", arg = "x")
  stop_if_not_scalar_character(bookmark, arg = "bookmark")
  stop_if_not_class(value, "external_img", arg = "value")
  docxpart_replace_img_at_bkm(
    node = x$doc_obj$get(),
    bookmark = bookmark,
    value = value
  )
  x
}

xml_replace_text_at_bkm <- function(node, bookmark, value) {
  text <- enc2utf8(value)
  xpath_ <- sprintf("/descendant::w:bookmarkStart[@w:name='%s']", bookmark)
  bm_start <- xml_find_first(node, xpath_)
  if (inherits(bm_start, "xml_missing")) {
    return(FALSE)
  }

  str_ <- sprintf(
    "/descendant::w:bookmarkStart[@w:name='%s']/following-sibling::w:r",
    bookmark
  )
  following_start <- sapply(xml_find_all(node, str_), xml_path)
  str_ <- sprintf(
    "/descendant::w:bookmarkEnd[@w:id='%s']/preceding-sibling::w:r",
    xml_attr(bm_start, "id")
  )
  preceding_end <- sapply(xml_find_all(node, str_), xml_path)

  match_path <- base::intersect(following_start, preceding_end)
  if (length(match_path) < 1) {
    stop_bookmark_not_in_one_paragraph(bookmark)
  }

  run_nodes <- xml_find_all(node, paste0(match_path, collapse = "|"))

  for (node in run_nodes[setdiff(seq_along(run_nodes), 1)]) {
    xml_remove(node)
  }

  xml_text(run_nodes[[1]]) <- text
  TRUE
}

docxpart_replace_img_at_bkm <- function(node, bookmark, value) {
  stop_if_not_scalar_character(bookmark, arg = "bookmark")
  stop_if_not_class(value, "external_img", arg = "value")

  bm_start <- bookmark_start_or_stop(node, bookmark)

  str_ <- sprintf(
    "/descendant::w:bookmarkStart[@w:name='%s']/following-sibling::w:r",
    bookmark
  )
  following_start <- sapply(xml_find_all(node, str_), xml_path)
  str_ <- sprintf(
    "/descendant::w:bookmarkEnd[@w:id='%s']/preceding-sibling::w:r",
    xml_attr(bm_start, "id")
  )
  preceding_end <- sapply(xml_find_all(node, str_), xml_path)

  match_path <- base::intersect(following_start, preceding_end)
  if (length(match_path) < 1) {
    stop_bookmark_not_in_one_paragraph(bookmark)
  }

  out <- to_wml(value, add_ns = TRUE)

  run_nodes <- xml_find_all(node, paste0(match_path, collapse = "|"))
  for (node in run_nodes[setdiff(seq_along(run_nodes), 1)]) {
    xml_remove(node)
  }
  xml_replace(run_nodes[[1]], as_xml_document(out))
}

#' @export
#' @rdname body_replace_text_at_bkm
headers_replace_text_at_bkm <- function(x, bookmark, value) {
  stop_if_not_scalar_character(value, arg = "value")
  stop_if_not_scalar_character(bookmark, arg = "bookmark")
  for (header in x$headers) {
    xml_replace_text_at_bkm(
      node = header$get(),
      bookmark = bookmark,
      value = value
    )
  }
  x
}

#' @export
#' @rdname body_replace_text_at_bkm
headers_replace_img_at_bkm <- function(x, bookmark, value) {
  for (header in x$headers) {
    docxpart_replace_img_at_bkm(
      node = header$get(),
      bookmark = bookmark,
      value = value
    )
  }
  x
}


#' @export
#' @rdname body_replace_text_at_bkm
footers_replace_text_at_bkm <- function(x, bookmark, value) {
  stop_if_not_scalar_character(value, arg = "value")
  stop_if_not_scalar_character(bookmark, arg = "bookmark")
  for (footer in x$footers) {
    xml_replace_text_at_bkm(
      node = footer$get(),
      bookmark = bookmark,
      value = value
    )
  }
  x
}

#' @export
#' @rdname body_replace_text_at_bkm
footers_replace_img_at_bkm <- function(x, bookmark, value) {
  for (footer in x$footers) {
    docxpart_replace_img_at_bkm(
      node = footer$get(),
      bookmark = bookmark,
      value = value
    )
  }
  x
}

#' @export
#' @title Add plots at bookmark location in a 'Word' document
#' @description
#' Use these functions if you want to replace a paragraph containing
#' a bookmark with a 'ggplot' or a base plot.
#' @param value a ggplot object for body_replace_gg_at_bkm() or a set plot instructions
#' body_replace_plot_at_bkm(), see plot_instr().
#' @param bookmark bookmark id
#' @param keep Should the bookmark be preserved? Defaults to `FALSE`,
#' i.e.the bookmark will be lost as a side effect.
#' @inheritParams body_add_gg
#'
#' @example inst/examples/example_body_replace_gg_at_bkm.R
body_replace_gg_at_bkm <- function(
  x,
  bookmark,
  value,
  width = 6,
  height = 5,
  res = 300,
  style = "Normal",
  scale = 1,
  keep = FALSE,
  ...
) {
  x <- cursor_bookmark(x, bookmark)
  x <- body_add_gg(
    x = x,
    value = value,
    width = width,
    height = height,
    res = res,
    style = style,
    scale = scale,
    pos = "on",
    ...
  )
  if (keep) {
    x <- body_bookmark(x, bookmark)
  }

  x
}

#' @export
#' @rdname body_replace_gg_at_bkm
body_replace_plot_at_bkm <- function(
  x,
  bookmark,
  value,
  width = 6,
  height = 5,
  res = 300,
  style = "Normal",
  keep = FALSE,
  ...
) {
  x <- cursor_bookmark(x, bookmark)
  x <- body_add_plot(
    x = x,
    value = value,
    width = width,
    height = height,
    res = res,
    style = style,
    pos = "on",
    ...
  )
  if (keep) {
    x <- body_bookmark(x, bookmark)
  }

  x
}

#' @export
#' @title Replace text anywhere in the document
#' @description Replace text anywhere in the document, or at a cursor.
#'
#' Replace all occurrences of old_value with new_value. This method
#' uses [grepl()]/[gsub()] for pattern matching; you may
#' supply arguments as required (and therefore use [regex()] features)
#' using the optional `...` argument.
#'
#' Note that by default, grepl/gsub will use `fixed=FALSE`, which means
#' that `old_value` and `new_value` will be interepreted as regular
#' expressions.
#'
#' **Chunking of text**
#'
#' Note that the behind-the-scenes representation of text in a Word document is
#' frequently not what you might expect! Sometimes a paragraph of text is broken
#' up (or "chunked") into several "runs," as a result of style changes, pauses
#' in text entry, later revisions and edits, etc. If you have not styled the
#' text, and have entered it in an "all-at-once" fashion, e.g. by pasting it or
#' by outputing it programmatically into your Word document, then this will
#' likely not be a problem. If you are working with a manually-edited document,
#' however, this can lead to unexpected failures to find text.
#'
#' You can use the officer function [docx_show_chunk()] to
#' show how the paragraph of text at the current cursor has been chunked into
#' runs, and what text is in each chunk. This can help troubleshoot unexpected
#' failures to find text.
#' @seealso [grepl()], [regex()], [docx_show_chunk()]
#' @author Frank Hangler, \email{frank@plotandscatter.com}
#' @param x a docx device
#' @param old_value the value to replace
#' @param new_value the value to replace it with
#' @param only_at_cursor if `TRUE`, only search-and-replace at the current
#' cursor; if `FALSE` (default), search-and-replace in the entire document
#' (this can be slow on large documents!)
#' @param warn warn if `old_value` could not be found.
#' @param ... optional arguments to grepl/gsub (e.g. `fixed=TRUE`)
#' @example inst/examples/example_body_replace_all_text.R
body_replace_all_text <- function(
  x,
  old_value,
  new_value,
  only_at_cursor = FALSE,
  warn = TRUE,
  ...
) {
  stop_if_not_scalar_character(old_value, arg = "old_value")
  stop_if_not_scalar_character(new_value, arg = "new_value")
  stop_if_not_scalar_logical(only_at_cursor, arg = "only_at_cursor")

  oldValue <- enc2utf8(old_value)
  newValue <- enc2utf8(new_value)

  replacement_count <- 0

  base_node <- if (only_at_cursor) {
    docx_current_block_xml(x)
  } else {
    docx_body_xml(x)
  }

  # For each matching text node...
  for (text_node in xml_find_all(base_node, ".//w:t")) {
    # ...if it contains the oldValue...
    if (grepl(oldValue, xml_text(text_node), ...)) {
      replacement_count <- replacement_count + 1
      # Replace the node text with the newValue.
      xml_text(text_node) <- gsub(oldValue, newValue, xml_text(text_node), ...)
    }
  }

  warn_nothing_replaced(oldValue, only_at_cursor)

  x
}

# The same seven lines stood in body_, headers_ and footers_replace_all_text,
# `search_zone_text` included. What none of them said is the thing that makes
# this warning hard to act on: Word may hold one word across several runs, so
# no single run holds the text whole and no replacement can match it.
# docx_show_chunk() is documented as the way to see that -- "most useful when
# trying to troubleshoot search-and-replace functionality" -- and the warning
# never named it.
warn_nothing_replaced <- function(
  old_value,
  only_at_cursor,
  call = parent.frame()
) {
  cli::cli_warn(
    c(
      "!" = "Found no instance of {.val {old_value}} {if (only_at_cursor) 'at the cursor' else 'in the document'}.",
      "i" = "Word may split the text across several runs; {.fn officer::docx_show_chunk} shows how it is held.",
      "i" = "Pass {.code warn = FALSE} to silence this."
    ),
    call = call
  )
}

#' @export
#' @title Show underlying text tag structure
#' @description Show the structure of text tags at the current cursor. This is
#' most useful when trying to troubleshoot search-and-replace functionality
#' using [body_replace_all_text()].
#' @seealso [body_replace_all_text()]
#' @param x a docx device
docx_show_chunk <- function(x) {
  cursor_elt <- docx_current_block_xml(x)
  text_nodes <- xml_find_all(cursor_elt, ".//w:t")
  msg <- paste0(length(text_nodes), " text nodes found at this cursor.")
  msg_detail <- ""
  for (text_node in text_nodes) {
    msg_detail <- paste0(
      msg_detail,
      paste0("\n  <w:t>: '", xml_text(text_node), "'")
    )
  }
  message(paste(msg, msg_detail))
  invisible(x)
}


#' @export
#' @rdname body_replace_all_text
#' @section header_replace_all_text:
#' Replacements will be performed in each header of all sections.
headers_replace_all_text <- function(
  x,
  old_value,
  new_value,
  only_at_cursor = FALSE,
  warn = TRUE,
  ...
) {
  stop_if_not_scalar_character(old_value, arg = "old_value")
  stop_if_not_scalar_character(new_value, arg = "new_value")
  stop_if_not_scalar_logical(only_at_cursor, arg = "only_at_cursor")

  oldValue <- enc2utf8(old_value)
  newValue <- enc2utf8(new_value)

  for (header in x$headers) {
    replacement_count <- 0

    base_node <- header$get()

    # For each matching text node...
    for (text_node in xml_find_all(base_node, ".//w:t")) {
      # ...if it contains the oldValue...
      if (grepl(oldValue, xml_text(text_node), ...)) {
        replacement_count <- replacement_count + 1
        # Replace the node text with the newValue.
        xml_text(text_node) <- gsub(
          oldValue,
          newValue,
          xml_text(text_node),
          ...
        )
      }
    }

    warn_nothing_replaced(oldValue, only_at_cursor)
  }

  x
}
#' @export
#' @rdname body_replace_all_text
#' @section header_replace_all_text:
#' Replacements will be performed in each footer of all sections.
footers_replace_all_text <- function(
  x,
  old_value,
  new_value,
  only_at_cursor = FALSE,
  warn = TRUE,
  ...
) {
  stop_if_not_scalar_character(old_value, arg = "old_value")
  stop_if_not_scalar_character(new_value, arg = "new_value")
  stop_if_not_scalar_logical(only_at_cursor, arg = "only_at_cursor")

  oldValue <- enc2utf8(old_value)
  newValue <- enc2utf8(new_value)

  for (footer in x$footers) {
    replacement_count <- 0

    base_node <- footer$get()

    # For each matching text node...
    for (text_node in xml_find_all(base_node, ".//w:t")) {
      # ...if it contains the oldValue...
      if (grepl(oldValue, xml_text(text_node), ...)) {
        replacement_count <- replacement_count + 1
        # Replace the node text with the newValue.
        xml_text(text_node) <- gsub(
          oldValue,
          newValue,
          xml_text(text_node),
          ...
        )
      }
    }

    warn_nothing_replaced(oldValue, only_at_cursor)
  }

  x
}

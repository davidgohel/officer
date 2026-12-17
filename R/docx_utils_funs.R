is_string <- function(x) {
  is.character(x) && length(x) == 1 && !is.na(x)
}
is_scalar_datetime <- function(x) {
  inherits(x, "POSIXt") && length(x) == 1 && !is.na(x)
}


#' @export
#' @title Number of blocks inside an rdocx object
#' @description Return the number of blocks inside an rdocx object.
#' This number also include the default section definition of a
#' Word document - default Word section is an uninvisible element.
#' @param x an rdocx object
#' @examples
#' # how many elements are there in an new document produced
#' # with the default template.
#' length(read_docx())
#' @family functions for Word document informations
length.rdocx <- function(x) {
  xml_length(xml_child(x$doc_obj$get(), "w:body"))
}


#' @export
#' @title Read document properties
#' @description Read Word or PowerPoint document properties
#' and get results in a data.frame.
#' @param x an `rdocx` or `rpptx` object
#' @examples
#' x <- read_docx()
#' doc_properties(x)
#' @return a data.frame
#' @family functions for Word document informations
#' @family functions for reading presentation information
doc_properties <- function(x) {
  if (inherits(x, "rdocx")) {
    cp <- x$doc_properties
  } else if (inherits(x, "rpptx") || inherits(x, "rxlsx")) {
    cp <- x$core_properties
  } else {
    stop_not_a_document(x, c("rdocx", "rpptx", "rxlsx"))
  }

  properties_custom <- x$doc_properties_custom

  out_custom <- data.frame(
    tag = properties_custom[, "name"],
    value = properties_custom[, "value"],
    stringsAsFactors = FALSE
  )
  out <- data.frame(
    tag = cp[, "name"],
    value = cp[, "value"],
    stringsAsFactors = FALSE
  )
  out <- rbind(out, out_custom)

  # Add app properties for rdocx
  if (inherits(x, "rdocx") && !is.null(x$app_properties)) {
    app_props <- x$app_properties$data
    app_props <- app_props[!is.na(app_props$value), , drop = FALSE]
    if (nrow(app_props) > 0) {
      out_app <- data.frame(
        tag = app_props$name,
        value = app_props$value,
        stringsAsFactors = FALSE
      )
      out <- rbind(out, out_app)
    }
  }

  row.names(out) <- NULL
  out
}

# Four of these blocks were identical but for the name of the property, so the
# sentence was written four times and the name pasted into it. None said what
# the value actually was: "The value for property 'title' is not a string."
# left the reader to guess whether they had passed a number, a vector of three,
# or a factor.
warn_core_property <- function(
  name,
  value,
  wanted,
  outcome,
  call = parent.frame()
) {
  cli::cli_warn(
    c(
      "!" = "The value of {.arg {name}} is not {wanted}: {.obj_type_friendly {value}}.",
      "i" = outcome
    ),
    call = call
  )
}

#' @export
#' @title Set document properties
#' @description set Word, PowerPoint or Excel document properties. These are not
#' visible in the document but are available as metadata of the document.
#'
#' Any character property can be added as a document property.
#' It provides an easy way to insert arbitrary fields. Given the challenges
#' that can be encountered with find-and-replace in word with officer, the
#' use of document fields and quick text fields provides a much more robust
#' approach to automatic document generation from R.
#' @note
#' The "modified" and "lastModifiedBy" properties are set when the document is
#' written: the current time, in UTC, and the name of the user
#' (`Sys.info()[["user"]]`). A document created from the default template, with
#' `read_docx()`, `read_pptx()` or `read_xlsx()` called without `path`, gets the
#' current time as "created" property and no "creator".
#'
#' To write a fixed date in "created" and "modified", set option
#' `officer_datetime` to a date-time:
#' `options(officer_datetime = as.POSIXct("2026-01-01", tz = "UTC"))`. The
#' "lastModifiedBy" property is then left empty. The same code then produces the
#' same file, byte for byte, whatever the user, the time zone or the locale,
#' which makes it possible to compare files with a checksum.
#' @param x an rdocx, rpptx or rxlsx object
#' @param title,subject,creator,description text fields
#' @param created a date-time object, written in UTC
#' @param hyperlink_base a string specifying the base URL for relative hyperlinks
#' in the document (only for rdocx).
#' @param ... named arguments (names are field names), each element is a single
#' character value specifying value associated with the corresponding field name.
#' These pairs of *key-value* are added as custom properties. If a value is
#' `NULL` or `NA`, the corresponding field is set to '' in the document properties.
#' @param values a named list (names are field names), each element is a single
#' character value specifying value associated with the corresponding field name.
#' If `values` is provided, argument `...` will be ignored.
#' @examples
#' x <- read_docx()
#' x <- set_doc_properties(x, title = "title",
#'   subject = "document subject", creator = "Me me me",
#'   description = "this document is empty",
#'   created = Sys.time(),
#'   yoyo = "yok yok",
#'   glop = "pas glop")
#' x <- doc_properties(x)
#' @family functions for Word document informations
set_doc_properties <- function(
  x,
  title = NULL,
  subject = NULL,
  creator = NULL,
  description = NULL,
  created = NULL,
  hyperlink_base = NULL,
  ...,
  values = NULL
) {
  if (inherits(x, "rdocx")) {
    cp <- x$doc_properties
  } else if (inherits(x, "rpptx") || inherits(x, "rxlsx")) {
    cp <- x$core_properties
  } else {
    stop_not_a_document(x, c("rdocx", "rpptx", "rxlsx"))
  }

  if (!is.null(title)) {
    if (!is_string(title)) {
      warn_core_property(
        "title",
        title,
        "a string",
        "It is set to {.val {''}} in the document properties."
      )
      title <- ""
    }
    cp["title", "value"] <- title
  }

  if (!is.null(subject)) {
    if (!is_string(subject)) {
      warn_core_property(
        "subject",
        subject,
        "a string",
        "It is set to {.val {''}} in the document properties."
      )
      subject <- ""
    }
    cp["subject", "value"] <- subject
  }

  if (!is.null(creator)) {
    if (!is_string(creator)) {
      warn_core_property(
        "creator",
        creator,
        "a string",
        "It is set to {.val {''}} in the document properties."
      )
      creator <- ""
    }
    cp["creator", "value"] <- creator
  }

  if (!is.null(description)) {
    if (!is_string(description)) {
      warn_core_property(
        "description",
        description,
        "a string",
        "It is set to {.val {''}} in the document properties."
      )
      description <- ""
    }
    cp["description", "value"] <- description
  }

  if (!is.null(created)) {
    if (!is_scalar_datetime(created)) {
      warn_core_property(
        "created",
        created,
        "a date-time",
        "It is left as it was in the document properties."
      )
    } else {
      cp["created", "value"] <- format_core_datetime(created)
    }
  }

  if (!is.null(hyperlink_base)) {
    if (!inherits(x, "rdocx")) {
      cli::cli_warn(
        c(
          "!" = "{.arg hyperlink_base} is only supported for Word documents.",
          "i" = "It will be ignored."
        )
      )
    } else if (!is_string(hyperlink_base)) {
      warn_core_property(
        "hyperlink_base",
        hyperlink_base,
        "a string",
        "It is left as it was in the document properties."
      )
    } else {
      if (is.null(x$app_properties)) {
        cli::cli_warn(
          c(
            "!" = "No app.xml file found in the document.",
            "i" = "{.arg hyperlink_base} will not be set."
          )
        )
      } else {
        x$app_properties["HyperlinkBase", "value"] <- hyperlink_base
      }
    }
  }

  if (is.null(values)) {
    values <- list(...)
  }

  if (length(values) > 0) {
    x$content_type$add_override(
      setNames(
        "application/vnd.openxmlformats-officedocument.custom-properties+xml",
        "/docProps/custom.xml"
      )
    )
    x$rel$add(
      id = paste0("rId", x$rel$get_next_id()),
      type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties",
      target = "docProps/custom.xml"
    )

    custom_props <- x$doc_properties_custom
    for (i in seq_along(values)) {
      .value. <- ""
      if (
        !is.null(values[[i]]) &&
          length(values[[i]]) == 1 &&
          !is.na(values[[i]])
      ) {
        .value. <- format(values[[i]])
        .value. <- enc2utf8(.value.)
      } else if (
        !is.null(values[[i]]) &&
          length(values[[i]]) == 1 &&
          is.na(values[[i]])
      ) {
        .value. <- ""
      } else if (is.null(values[[i]])) {
        .value. <- ""
      } else if (length(values[[i]]) != 1) {
        .value. <- ""
        warn_core_property(
          names(values)[i],
          values[[i]],
          "a single value",
          "It is set to {.val {''}} in the document properties."
        )
      }
      custom_props[names(values)[i], "value"] <- .value.
    }
    x$doc_properties_custom <- custom_props
  }

  if (inherits(x, "rdocx")) {
    x$doc_properties <- cp
  } else {
    x$core_properties <- cp
  }

  x
}


#' @export
#' @title List Word bookmarks
#' @description List bookmarks id that can be found in a
#' 'Word' document.
#' @param x an `rdocx` object
#' @examples
#' library(officer)
#'
#' doc_1 <- read_docx()
#' doc_1 <- body_add_par(doc_1, "centered text", style = "centered")
#' doc_1 <- body_bookmark(doc_1, "text_to_replace_1")
#' doc_1 <- body_add_par(doc_1, "centered text", style = "centered")
#' doc_1 <- body_bookmark(doc_1, "text_to_replace_2")
#'
#' docx_bookmarks(doc_1)
#'
#' docx_bookmarks(read_docx())
#' @family functions for Word document informations
docx_bookmarks <- function(x) {
  stop_if_not_class(x, "rdocx", arg = "x")

  doc_ <- xml_find_all(x$doc_obj$get(), "/descendant::w:bookmarkStart[@w:name]")
  setdiff(xml_attr(doc_, "name"), "_GoBack")
}

#' @export
#' @title 'Word' page layout
#' @description Get page width, page height and margins (in inches), and the
#' size of the body of the page, where text and tables go. For an `rdocx`
#' object, the values are those of the section where the cursor is. A
#' section made with [prop_section()], or the default section of an RTF
#' document made with [rtf_doc()], can be measured too.
#'
#' The body is the page without its margins (and the gutter): it is the
#' room that a table split into pages can take, see for example
#' `flextable::split_to_pages()`. Page headers and footers are drawn in the
#' margins; if a page header is higher than the top margin, 'Word' moves the
#' body down and the body is smaller than measured here. With several
#' section columns, each column is narrower than the body.
#' @param x an `rdocx` object, a [prop_section()] object or an `rtf` object
#' made with [rtf_doc()].
#' @return a list with `page` (width and height), `landscape`, `margins`
#' (top, bottom, left, right, header, footer) and `body` (width and
#' height), in inches.
#' @examples
#' docx_dim(read_docx())
#'
#' # a landscape section
#' sec <- prop_section(page_size = page_size(orient = "landscape"))
#' docx_dim(sec)$body
#' @family functions for Word document informations
docx_dim <- function(x) {
  if (inherits(x, "rtf")) {
    x <- x$default_section
  }
  if (inherits(x, "prop_section")) {
    sd <- prop_section_dimensions(x)
  } else if (inherits(x, "rdocx")) {
    cursor <- as.character(x$officer_cursor)
    if (is.na(cursor)) {
      next_section <- xml_find_first(
        x$doc_obj$get(),
        "/w:document/w:body/w:sectPr"
      )
    } else {
      xpath_ <- paste0(
        file.path(cursor, "following-sibling::w:sectPr"),
        "|",
        file.path(cursor, "following-sibling::w:p/w:pPr/w:sectPr"),
        "|",
        "//w:sectPr"
      )
      next_section <- xml_find_first(x$doc_obj$get(), xpath_)
    }

    sd <- section_dimensions(next_section)
    sd$page <- sd$page / (20 * 72)
    sd$margins <- sd$margins / (20 * 72)
    gutter <- as.numeric(xml_attr(
      xml_find_first(next_section, "w:pgMar"),
      "gutter"
    ))
    sd$gutter <- if (is.na(gutter)) 0 else gutter / (20 * 72)
  } else {
    stop_not_a_document(x, c("rdocx", "prop_section", "rtf"))
  }
  gutter <- sd$gutter
  sd$gutter <- NULL
  sd$body <- c(
    width = unname(
      sd$page["width"] - sd$margins["left"] - sd$margins["right"] - gutter
    ),
    height = unname(
      sd$page["height"] - sd$margins["top"] - sd$margins["bottom"]
    )
  )
  sd
}

# The dimensions of a prop_section, in inches, as docx_dim() gives them.
prop_section_dimensions <- function(x) {
  size <- x$page_size %||% page_size()
  mar <- x$page_margins %||% page_mar()
  value <- function(z) if (is.null(z)) NA_real_ else as.numeric(z)
  list(
    page = c(width = value(size$width), height = value(size$height)),
    landscape = identical(size$orient, "landscape"),
    margins = c(
      top = value(mar$top),
      bottom = value(mar$bottom),
      left = value(mar$left),
      right = value(mar$right),
      header = value(mar$header),
      footer = value(mar$footer)
    ),
    gutter = value(mar$gutter %||% 0)
  )
}

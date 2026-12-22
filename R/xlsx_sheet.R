# A sheet: its cells kept in a store and written once, the collection of
# the sheets of a workbook.

# sheet ------------------------------------------------------------
sheet <- R6Class(
  "sheet",
  inherit = openxml_document,
  public = list(
    feed = function(file) {
      private$filename <- file
      private$doc <- read_xml(file)
      private$chunks <- list()
      private$n_chunks <- 0L
      private$row_attrs <- character(0)
      private$heights <- numeric(0)
      private$loaded <- FALSE
      private$dirty <- FALSE

      private$rels_filename <- file.path(
        dirname(file),
        "_rels",
        paste0(basename(file), ".rels")
      )

      if (file.exists(private$rels_filename)) {
        private$rels_doc <- relationship$new()$feed_from_xml(
          private$rels_filename
        )
      } else {
        new_rel <- relationship$new()
        new_rel$write(private$rels_filename)
        private$rels_doc <- new_rel
      }
      self
    },

    # Cells are kept in a store and written once, by flush(): a sheet held
    # as an XML tree while it is written costs the whole sheet at each call.
    add_cells = function(rows, cols, cells) {
      private$load_cells()
      # the list doubles when full: appending one element at a time to an R
      # list copies it whole each time
      n <- private$n_chunks + 1L
      if (n > length(private$chunks)) {
        length(private$chunks) <- max(16L, 2L * length(private$chunks))
      }
      private$chunks[[n]] <- list(
        rows = as.integer(rows),
        cols = as.integer(cols),
        cells = enc2utf8(as.character(cells))
      )
      private$n_chunks <- n
      private$dirty <- TRUE
      invisible(self)
    },

    set_heights = function(rows, heights) {
      private$load_cells()
      private$heights[as.character(rows)] <- heights
      private$dirty <- TRUE
      invisible(self)
    },

    # Writing is deferred to flush(), called by print().
    # `reparse` is unused, kept for the signature of openxml_document
    save = function(reparse = TRUE) {
      private$dirty <- TRUE
      invisible(self)
    },

    flush = function() {
      if (!private$dirty) {
        return(invisible(self))
      }
      private$doc <- read_xml(
        as.character(private$doc),
        options = c("NSCLEAN", "NOBLANKS")
      )
      if (!private$loaded) {
        write_xml(private$doc, file = private$filename)
      } else {
        private$write_with_cells()
      }
      if (nrow(self$rel_df()) > 0) {
        private$rels_doc$write(private$rels_filename)
      }
      private$dirty <- FALSE
      invisible(self)
    }
  ),
  private = list(
    chunks = NULL,
    n_chunks = 0L,
    row_attrs = NULL,
    heights = NULL,
    loaded = FALSE,
    dirty = FALSE,

    # the cells of a sheet read from a file go once into the store; the
    # tree keeps an empty sheetData
    load_cells = function() {
      if (private$loaded) {
        return(invisible())
      }
      ns <- ssml_ns
      row_nodes <- xml_find_all(private$doc, "d1:sheetData/d1:row", ns = ns)
      if (length(row_nodes)) {
        row_num <- as.integer(xml_attr(row_nodes, "r"))
        attrs <- vapply(
          row_nodes,
          function(node) {
            a <- xml_attrs(node)
            a <- a[!names(a) %in% c("r", "spans")]
            if (!length(a)) {
              return("")
            }
            paste0(
              " ",
              names(a),
              "=\"",
              htmlEscapeCopy(a),
              "\"",
              collapse = ""
            )
          },
          character(1L)
        )
        private$row_attrs <- setNames(attrs, row_num)[attrs != ""]
        cell_nodes <- xml_find_all(row_nodes, "d1:c", ns = ns)
        if (length(cell_nodes)) {
          refs <- xml_attr(cell_nodes, "r")
          private$n_chunks <- 1L
          private$chunks[[1L]] <- list(
            rows = as.integer(gsub("^[A-Z]+", "", refs)),
            cols = col_to_int(gsub("[0-9]+$", "", refs)),
            cells = vapply(cell_nodes, as.character, character(1L))
          )
        }
        xml_remove(row_nodes)
      }
      dim_node <- xml_find_first(private$doc, "d1:dimension", ns = ns)
      if (!inherits(dim_node, "xml_missing")) {
        xml_remove(dim_node)
      }
      private$loaded <- TRUE
      invisible()
    },

    # the sheet around an empty sheetData, the rows streamed in between
    write_with_cells = function() {
      text <- as.character(private$doc)
      at <- regexpr("<sheetData/>", text, fixed = TRUE)
      if (at < 0) {
        cli::cli_abort("Internal error: no empty {.code sheetData} to fill.")
      }
      before <- substr(text, 1L, at - 1L)
      after <- substr(text, at + attr(at, "match.length"), nchar(text))

      chunks <- private$chunks[seq_len(private$n_chunks)]
      rows <- unlist(lapply(chunks, `[[`, "rows"), use.names = FALSE)
      cols <- unlist(lapply(chunks, `[[`, "cols"), use.names = FALSE)
      cells <- unlist(lapply(chunks, `[[`, "cells"), use.names = FALSE)
      # the last write of a cell wins; the key is unique, a row holding at
      # most xlsx_max_cols columns
      keep <- !duplicated(rows * (xlsx_max_cols + 1L) + cols, fromLast = TRUE)
      rows <- rows[keep]
      cols <- cols[keep]
      cells <- cells[keep]
      filled <- merged_cells_styled(private$doc, rows, cols, cells)
      rows <- c(rows, filled$rows)
      cols <- c(cols, filled$cols)
      cells <- c(cells, filled$cells)
      content <- character(0)
      if (length(cells)) {
        o <- order(rows, cols)
        content <- vapply(
          split(cells[o], rows[o]),
          paste0,
          character(1L),
          collapse = ""
        )
      }
      all_rows <- sort(unique(c(
        as.integer(names(content)),
        as.integer(names(private$row_attrs)),
        as.integer(names(private$heights))
      )))
      key <- as.character(all_rows)
      attrs <- unname(private$row_attrs[key])
      attrs[is.na(attrs)] <- ""
      # a height set here replaces the one the row had
      ht <- unname(private$heights[key])
      has_ht <- !is.na(ht)
      attrs[has_ht] <- paste0(
        gsub(" (ht|customHeight)=\"[^\"]*\"", "", attrs[has_ht]),
        sprintf(
          " ht=\"%s\" customHeight=\"1\"",
          format(ht[has_ht], digits = 15)
        )
      )
      inside <- unname(content[key])
      inside[is.na(inside)] <- ""
      row_xml <- ifelse(
        nzchar(inside),
        sprintf("<row r=\"%d\"%s>%s</row>", all_rows, attrs, inside),
        sprintf("<row r=\"%d\"%s/>", all_rows, attrs)
      )

      con <- file(private$filename, open = "wb")
      on.exit(close(con))
      writeLines(enc2utf8(before), con, sep = "", useBytes = TRUE)
      writeLines("<sheetData>", con, sep = "", useBytes = TRUE)
      by_block <- split(row_xml, ceiling(seq_along(row_xml) / 1000))
      for (block in by_block) {
        writeLines(paste0(block, collapse = ""), con, sep = "", useBytes = TRUE)
      }
      writeLines("</sheetData>", con, sep = "", useBytes = TRUE)
      writeLines(enc2utf8(after), con, sep = "", useBytes = TRUE)
      invisible()
    }
  )
)

# The cells of a merged range that were not written take the style of its top
# left cell. Excel draws the fill of a merge from that cell, but each border
# from the cell it runs along: without this, a border given to the merge
# covers its first column only (seen in Excel, 2026-12-22). A cell written in
# the range keeps its own style, as flextable gives each cell its borders.
merged_cells_styled <- function(doc, rows, cols, cells) {
  none <- list(rows = integer(0), cols = integer(0), cells = character(0))
  refs <- xml_attr(xml_find_all(doc, "//*[local-name()='mergeCell']"), "ref")
  if (!length(refs) || !length(cells)) {
    return(none)
  }
  key <- rows * (xlsx_max_cols + 1L) + cols
  out <- none
  for (ref in refs) {
    ends <- lapply(strsplit(ref, ":", fixed = TRUE)[[1]], parse_cell_ref)
    top <- ends[[1]]$row + 1L
    left <- ends[[1]]$col + 1L
    first <- match(top * (xlsx_max_cols + 1L) + left, key)
    if (is.na(first)) {
      next
    }
    style <- regmatches(cells[first], regexpr(" s=\"[0-9]+\"", cells[first]))
    if (!length(style)) {
      next
    }
    grid <- expand.grid(
      row = seq(top, ends[[2]]$row + 1L),
      col = seq(left, ends[[2]]$col + 1L)
    )
    absent <- !(grid$row * (xlsx_max_cols + 1L) + grid$col) %in% key
    if (!any(absent)) {
      next
    }
    grid <- grid[absent, , drop = FALSE]
    out$rows <- c(out$rows, grid$row)
    out$cols <- c(out$cols, grid$col)
    out$cells <- c(
      out$cells,
      sprintf("<c r=\"%s%d\"%s/>", int_to_col(grid$col), grid$row, style)
    )
  }
  out
}

# dir_sheets ----
dir_sheet <- R6Class(
  "dir_sheet",
  public = list(
    initialize = function(x) {
      private$package_dir <- x$package_dir
      private$worksheets <- x$worksheets
      private$sheets_path <- "xl/worksheets"
      self$update()
    },

    update = function() {
      sheets_dir <- file.path(private$package_dir, private$sheets_path)
      filenames <- list.files(
        path = sheets_dir,
        pattern = "\\.xml$",
        full.names = TRUE
      )

      # a sheet already known is kept: its cells may not be written yet
      known <- private$collection
      private$collection <- lapply(
        filenames,
        function(x, path) {
          if (!is.null(known[[basename(x)]])) {
            known[[basename(x)]]
          } else {
            sheet$new(path)$feed(x)
          }
        },
        private$sheets_path
      )

      names(private$collection) <- sapply(private$collection, function(x) {
        x$name()
      })
      private$sheet_files <- private$worksheets$sheet_files()
      self
    },

    # The files of the sheets, in the order of the tabs. Kept by update(),
    # called when a sheet is added or removed: get_sheet() is called for
    # every write.
    get_sheet_list = function() {
      private$sheet_files
    },

    get_sheet = function(id) {
      n_sheets <- self$length()
      if (is.null(id) || !between(id, 1, n_sheets)) {
        cli::cli_abort(c(
          "No sheet at position {.val {id}}.",
          "i" = "The workbook holds {n_sheets} sheet{?s}: {.fn sheet_names} lists them."
        ))
      }
      sheet_files <- self$get_sheet_list()
      index <- which(names(private$collection) == sheet_files[id])
      private$collection[[index]]
    },

    length = function() {
      length(private$collection)
    },

    flush = function() {
      for (sh in private$collection) {
        sh$flush()
      }
      invisible(self)
    }
  ),
  private = list(
    collection = NULL,
    sheet_files = NULL,
    worksheets = NULL,
    package_dir = NULL,
    sheets_path = NULL
  )
)

# The sheet object of a sheet name, found by its tab.
sheet_object <- function(x, sheet) {
  x$sheets$get_sheet(which(x$worksheets$sheet_names() == sheet))
}

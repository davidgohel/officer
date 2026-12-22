# The workbook: its sheets in workbook.xml, reading, adding, removing and
# selecting sheets, and writing the file.

# worksheets ------------------------------------------------------------

worksheets <- R6Class(
  "worksheets",
  inherit = openxml_document,

  public = list(
    initialize = function(path) {
      super$initialize(character(0))
      private$package_dir <- path
      workbook_file <- file.path(path, "xl", "workbook.xml")
      self$feed(workbook_file)

      sheets_df <- self$get_sheets_df()
      private$sheet_id <- sheets_df$sheet_id
      private$sheet_rid <- sheets_df$rid
      private$sheet_name <- sheets_df$name
    },

    # activeTab is the position of the sheet in <sheets>, from 0, not its
    # sheetId: the two differ once a sheet has been removed
    view_on_sheet = function(sheet) {
      wb_view <- xml_find_first(self$get(), "d1:bookViews/d1:workbookView")
      xml_attr(wb_view, "activeTab") <- match(sheet, private$sheet_name) - 1L
      self$save()
    },

    active_sheet = function() {
      active <- private$active_tab()
      private$sheet_name[min(active + 1L, length(private$sheet_name))]
    },

    add_sheet = function(target, label) {
      private$rels_doc$add(
        id = paste0("rId", private$rels_doc$get_next_id()),
        type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
        target = target
      )
      rels <- private$rels_doc$get_data()
      rid <- rels[rels$target %in% target, "id"]

      ids <- private$sheet_id
      new_id <- if (length(ids)) max(ids) + 1L else 1L

      private$sheet_id <- c(private$sheet_id, new_id)
      private$sheet_rid <- c(private$sheet_rid, rid)
      private$sheet_name <- c(private$sheet_name, label)

      # One entry is added: rewriting the list from the names, ids and
      # relationships lost the other attributes of a sheet read from a file,
      # such as state="hidden". `name` is set apart, being also the argument
      # of ssml_add_child() that names the element.
      node <- ssml_add_child(private$sheets_node(), "sheet")
      xml_set_attr(node, "name", label)
      xml_set_attr(node, "sheetId", new_id)
      xml_set_attr(
        node,
        "r:id",
        rid,
        ns = c(
          r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        )
      )

      self
    },

    get_new_sheetname = function() {
      sheet_dir <- file.path(private$package_dir, "xl/worksheets")
      if (!file.exists(sheet_dir)) {
        dir.create(
          file.path(sheet_dir, "_rels"),
          showWarnings = FALSE,
          recursive = TRUE
        )
      }

      next_part_name(sheet_dir, "sheet")
    },

    sheet_names = function() {
      private$sheet_name
    },

    # The file of each sheet, in the order of the tabs: the target of the
    # relationship of the tab. The order of the files (sheet1.xml,
    # sheet2.xml) is not the order of the tabs once they have been moved.
    sheet_files = function() {
      rels <- private$rels_doc$get_data()
      basename(rels$target[match(private$sheet_rid, rels$id)])
    },

    get_sheets_df = function() {
      sheet_nodes <- xml_children(private$sheets_node())
      data.frame(
        stringsAsFactors = FALSE,
        name = xml_attr(sheet_nodes, "name"),
        sheet_id = as.integer(xml_attr(sheet_nodes, "sheetId")),
        rid = xml_attr(sheet_nodes, "id")
      )
    },

    remove_sheet = function(label) {
      df <- self$get_sheets_df()
      idx <- which(df$name == label)
      if (!length(idx)) {
        cli::cli_abort("Sheet {.val {label}} not found.")
      }
      rid <- df$rid[idx]

      # the active sheet stays the active one, or the one taking the place
      # of the removed sheet
      wb_view <- xml_find_first(self$get(), "d1:bookViews/d1:workbookView")
      active <- private$active_tab()
      if (idx - 1L < active) {
        active <- active - 1L
      }
      active <- min(active, nrow(df) - 2L)
      if (!inherits(wb_view, "xml_missing")) {
        xml_attr(wb_view, "activeTab") <- max(active, 0L)
      }

      # drop relationship in workbook.xml.rels -- relationship$remove()
      # matches by basename(target), so look up target first
      rels_df <- private$rels_doc$get_data()
      target <- rels_df$target[rels_df$id == rid]
      if (length(target)) {
        private$rels_doc$remove(target[1])
      }

      # drop <sheet> entry in workbook.xml
      sheet_nodes <- xml_children(private$sheets_node())
      xml_remove(sheet_nodes[[idx]])

      # drop private state
      private$sheet_id <- private$sheet_id[-idx]
      private$sheet_rid <- private$sheet_rid[-idx]
      private$sheet_name <- private$sheet_name[-idx]

      self$save()
      self
    }
  ),
  private = list(
    sheet_id = NULL,
    sheet_rid = NULL,
    sheet_name = NULL,
    package_dir = NULL,

    sheets_node = function() {
      node <- xml_find_first(self$get(), "d1:sheets", ns = ssml_ns)
      if (inherits(node, "xml_missing")) {
        cli::cli_abort("No {.code <sheets>} element in workbook.xml.")
      }
      node
    },

    # activeTab, 0 when the workbook does not say
    active_tab = function() {
      wb_view <- xml_find_first(self$get(), "d1:bookViews/d1:workbookView")
      active <- as.integer(xml_attr(wb_view, "activeTab"))
      if (is.na(active)) 0L else active
    }
  )
)

# read_xlsx ----
#' @export
#' @title Read or create an 'Excel' workbook
#' @description Read a workbook from an xlsx file, or create a new one when
#' no file is given: it then holds one empty sheet, named "Feuil1". Write
#' into it with [sheet_write_data()] and [sheet_add_drawing()], then save it
#' with `print(x, target = "file.xlsx")`.
#' @param path path to an xlsx file; `NULL` for a new workbook.
#' @param x a workbook made with `read_xlsx()`
#' @return a workbook, an object of class `rxlsx`.
#' @examples
#' read_xlsx()
read_xlsx <- function(path = NULL) {
  if (!is.null(path) && !file.exists(path)) {
    cli::cli_abort("Could not find file {.file {path}}.")
  }

  from_template <- is.null(path)
  if (from_template) {
    path <- system.file(package = "officer", "template/template.xlsx")
  }

  if (!grepl("\\.xlsx$", path, ignore.case = TRUE)) {
    cli::cli_abort("{.fn read_xlsx} only supports {.file .xlsx} files.")
  }

  package_dir <- tempfile()
  unpack_folder(file = path, folder = package_dir)

  obj <- structure(
    list(package_dir = package_dir),
    class = "rxlsx"
  )

  obj$content_type <- content_type$new(package_dir)
  obj$worksheets <- worksheets$new(package_dir)
  obj$sheets <- dir_sheet$new(obj)
  obj$styles <- xlsx_styles$new(package_dir)
  obj$core_properties <- read_core_properties(obj$package_dir)
  if (from_template) {
    obj$core_properties <- reset_template_properties(obj$core_properties)
  }
  obj$doc_properties_custom <- read_custom_properties(package_dir)

  obj$rel <- relationship$new()
  obj$rel$feed_from_xml(file.path(package_dir, "_rels", ".rels"))

  obj
}

#' @export
#' @title Add a sheet
#' @description Add a sheet at the end of a workbook. The new sheet becomes
#' the selected one.
#'
#' A new workbook made with [read_xlsx()] already holds a sheet, "Feuil1":
#' it is kept. Remove it with [sheet_remove()] if it is not wanted.
#'
#' The name follows the rules of 'Excel' (see [xlsx_check_sheet_name()]), and
#' cannot be the name of a sheet of the workbook, whatever its case.
#' @param x a workbook made with [read_xlsx()]
#' @param label the name of the sheet
#' @return the workbook
#' @examples
#' x <- read_xlsx()
#' x <- add_sheet(x, label = "new sheet")
#' sheet_names(x)
add_sheet <- function(x, label) {
  stop_if_not_class(x, "rxlsx", arg = "x")
  validate_sheet_name(label)
  # Excel compares sheet names without case: "feuil1" is "Feuil1"
  known <- x$worksheets$sheet_names()
  taken <- known[tolower(known) == tolower(label)]
  if (length(taken)) {
    cli::cli_abort(c(
      "Sheet {.val {label}} already exists.",
      "x" = if (!identical(taken, label)) {
        "'Excel' reads it as {.val {taken}}: it compares names without case."
      },
      "i" = "Choose another name, or remove the sheet first with {.fn sheet_remove}."
    ))
  }

  sheet_file <- x$worksheets$get_new_sheetname()

  xml_file <- file.path(x$package_dir, "xl/worksheets", sheet_file)

  template_file <- system.file(package = "officer", "template/sheet.xml")
  file.copy(template_file, xml_file, copy.mode = FALSE)

  rel_filename <- file.path(
    dirname(xml_file),
    "_rels",
    paste0(basename(xml_file), ".rels")
  )
  dir.create(dirname(rel_filename), showWarnings = FALSE)
  template_rel_file <- system.file(
    package = "officer",
    "template/sheet.xml.rels"
  )
  file.copy(template_rel_file, rel_filename, copy.mode = FALSE)

  # the workbook: the relationship and the <sheet> entry of the new sheet
  x$worksheets$add_sheet(
    target = file.path("worksheets", sheet_file),
    label = label
  )

  partname <- file.path("/xl/worksheets", sheet_file)
  override <- setNames(
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
    partname
  )
  x$content_type$add_override(value = override)

  x$sheets$update()

  sheet_select(x, sheet = label)
}

#' @export
#' @title Remove a sheet
#' @description Remove a sheet, and what it holds, from a workbook. The
#' selected sheet stays selected; when it is the one removed, the sheet that
#' takes its place is selected.
#' @param x a workbook made with [read_xlsx()]
#' @param sheet the name of the sheet to remove
#' @return the workbook, invisibly
#' @examples
#' wb <- read_xlsx()
#' wb <- add_sheet(wb, "kept")
#' default_name <- sheet_names(wb)[1]
#' wb <- sheet_remove(wb, sheet = default_name)
#' print(wb, target = tempfile(fileext = ".xlsx"))
sheet_remove <- function(x, sheet) {
  check_write_target(x, sheet)

  idx <- match(sheet, x$worksheets$sheet_names())
  sheet_basename <- x$worksheets$sheet_files()[idx]

  # remove files on disk
  xml_path <- file.path(x$package_dir, "xl/worksheets", sheet_basename)
  rels_path <- file.path(
    x$package_dir,
    "xl/worksheets/_rels",
    paste0(sheet_basename, ".rels")
  )
  if (file.exists(xml_path)) {
    file.remove(xml_path)
  }
  if (file.exists(rels_path)) {
    file.remove(rels_path)
  }

  # remove content-type override
  partname <- paste0("/xl/worksheets/", sheet_basename)
  x$content_type$remove_slide(partname)

  # update workbook XML: <sheet> entry, rels, private state
  x$worksheets$remove_sheet(sheet)

  # refresh the sheet collection
  x$sheets$update()

  # the removed sheet may have been the selected one
  if (length(x$worksheets$sheet_names())) {
    x <- sheet_select(x, x$worksheets$active_sheet())
  }

  invisible(x)
}

#' @export
#' @rdname read_xlsx
length.rxlsx <- function(x) {
  x$sheets$length()
}

#' @export
#' @title Sheet names of an xlsx workbook
#' @description Return the sheet names of an `rxlsx` object, in the
#' order they appear in the workbook.
#' @param x a workbook made with [read_xlsx()]
#' @return A character vector of sheet names.
#' @examples
#' wb <- read_xlsx()
#' sheet_names(wb)
#'
#' wb <- add_sheet(wb, label = "new sheet")
#' sheet_names(wb)
sheet_names <- function(x) {
  stop_if_not_class(x, "rxlsx", arg = "x")
  x$worksheets$sheet_names()
}

#' @export
#' @title Select a sheet
#' @description Make a sheet the one selected, and shown, when the workbook
#' is opened.
#' @param x a workbook made with [read_xlsx()]
#' @param sheet the name of the sheet
#' @return the workbook
#' @examples
#' x <- read_xlsx()
#' first <- sheet_names(x)[1]
#' x <- add_sheet(x, label = "new sheet")
#' x <- sheet_select(x, sheet = first)
#' print(x, target = tempfile(fileext = ".xlsx"))
sheet_select <- function(x, sheet) {
  check_write_target(x, sheet)
  x$worksheets$view_on_sheet(sheet)
  active_index <- which(x$worksheets$sheet_names() == sheet)
  for (i in seq_len(x$sheets$length())) {
    sheet_obj <- x$sheets$get_sheet(i)
    sv <- xml_find_first(
      sheet_obj$get(),
      "d1:sheetViews/d1:sheetView",
      ns = ssml_ns
    )
    if (!inherits(sv, "xml_missing")) {
      if (i == active_index) {
        xml_attr(sv, "tabSelected") <- "1"
      } else {
        xml_attr(sv, "tabSelected") <- "0"
      }
    }
    sheet_obj$save()
  }
  x
}

#' @export
#' @param target path to the xlsx file to write; without it, `print()` lists
#' the sheets of the workbook.
#' @param ... unused
#' @rdname read_xlsx
#' @examples
#' x <- read_xlsx()
#' print(x, target = tempfile(fileext = ".xlsx"))
print.rxlsx <- function(x, target = NULL, ...) {
  if (is.null(target)) {
    cat("xlsx document with", length(x), "sheet(s):\n")
    print(x$worksheets$sheet_names())
    return(invisible())
  }

  if (!grepl(x = target, pattern = "\\.(xlsx)$", ignore.case = TRUE)) {
    cli::cli_abort(c(
      "{.file {target}} does not end in {.file .xlsx}.",
      "i" = "A workbook is written to a file named {.file name.xlsx}."
    ))
  }

  x$sheets$flush()
  x$worksheets$save()
  x$content_type$save()
  x$styles$save()

  x$core_properties <- update_core_properties(x$core_properties)
  write_core_properties(x$core_properties, x$package_dir)
  if (nrow(x$doc_properties_custom$data) > 0) {
    write_custom_properties(x$doc_properties_custom, x$package_dir)
  }
  x$rel$write(file.path(x$package_dir, "_rels", ".rels"))

  target <- pack_folder(folder = x$package_dir, target = target)
  fix_zip_dates(target)
  invisible(target)
}

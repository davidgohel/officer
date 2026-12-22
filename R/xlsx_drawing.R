# The drawing part of a sheet: anchors, images, text boxes and charts.

# xlsx_drawing ----

#' @export
#' @title URIs for chart relationships in xlsx drawings
#' @description Returns the pair of URIs needed by
#' [xlsx_drawing] to embed a chart into a sheet, keeping the
#' relationship type and graphic URI consistent so Excel opens the
#' file without repair.
#' @param kind chart family. `"drawingml"` covers classic charts
#' (bar, line, pie, scatter, area, bubble, radar, stock).
#' `"chartex"` covers the newer family (boxplot, funnel, histogram,
#' pareto, sunburst, treemap, waterfall).
#' @return a named list with elements `rel_type` and `graphic_uri`.
#' @examples
#' ooxml_chart_uris("drawingml")
#' ooxml_chart_uris("chartex")
#' @keywords internal
ooxml_chart_uris <- function(kind = c("drawingml", "chartex")) {
  kind <- match.arg(kind)
  if (kind == "drawingml") {
    list(
      rel_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
      graphic_uri = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    )
  } else {
    list(
      rel_type = "http://schemas.microsoft.com/office/2014/relationships/chartEx",
      graphic_uri = "http://schemas.microsoft.com/office/drawing/2014/chartex"
    )
  }
}

# Translate the user-facing `anchor` string of sheet_add_drawing methods
# into a (from, to) pair consumed by add_*_anchor R6 methods.
#   NULL       -> list(from = NULL, to = NULL)  (fixed-position)
#   "B2"       -> list(from = "B2", to = NULL)  (move only)
#   "B2:H20"   -> list(from = "B2", to = "H20") (move + size)
parse_anchor <- function(anchor) {
  if (is.null(anchor)) {
    return(list(from = NULL, to = NULL))
  }
  if (!is.character(anchor) || length(anchor) != 1L || !nzchar(anchor)) {
    cli::cli_abort(c(
      "Incorrect input for {.arg anchor}.",
      "x" = if (!is.character(anchor)) {
        "Expected a single string but got {.obj_type_friendly {anchor}}."
      } else if (length(anchor) != 1L) {
        "{.arg anchor} holds {length(anchor)} values, and one is expected."
      } else {
        "{.arg anchor} is the empty string."
      },
      "i" = "One cell to place it, {.val B2}, or a range to size it, {.val B2:H20}.",
      "i" = "{.code NULL} leaves it at a fixed position, moving with neither."
    ))
  }
  if (grepl(":", anchor, fixed = TRUE)) {
    parts <- strsplit(anchor, ":", fixed = TRUE)[[1]]
    if (length(parts) != 2L || !all(nzchar(parts))) {
      cli::cli_abort(c(
        "Incorrect input for {.arg anchor}.",
        "x" = "{.val {anchor}} is not a range of two cells.",
        "i" = "A range is {.val FROM:TO}, as in {.val B2:H20}."
      ))
    }
    return(list(from = parts[1], to = parts[2]))
  }
  list(from = anchor, to = NULL)
}

# Wrap a drawing inner element (e.g. <xdr:graphicFrame>, <xdr:pic>) in
# one of the three OOXML anchor envelopes:
#   - <xdr:twoCellAnchor editAs="..."> when both `from` and `to` are
#     supplied (Excel default: "Move and size with cells")
#   - <xdr:oneCellAnchor> when only `from` is supplied (width/height
#     in inches define the size)
#   - <xdr:absoluteAnchor> otherwise (left/top/width/height in inches)
# `from`/`to` are Excel cell references like "B2", "H20".
build_anchor_xml <- function(
  inner_xml,
  from = NULL,
  to = NULL,
  edit_as = "twoCell",
  left = 1,
  top = 1,
  width = 6,
  height = 4
) {
  emu_per_in <- 914400
  sizes <- c(left = left, top = top, width = width, height = height)
  if (
    !is.numeric(sizes) ||
      length(sizes) != 4L ||
      anyNA(sizes) ||
      any(sizes[c("left", "top")] < 0) ||
      any(sizes[c("width", "height")] <= 0)
  ) {
    cli::cli_abort(
      c(
        "A drawing cannot be placed there.",
        "x" = "{.arg left} and {.arg top} must be 0 or more, {.arg width} and {.arg height} more than 0, in inches.",
        "i" = "They are {paste(names(sizes), '=', format(sizes, trim = TRUE), collapse = ', ')}."
      ),
      call = NULL
    )
  }
  ns_decl <- paste0(
    " xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\"",
    " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"",
    " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\""
  )
  if (!is.null(to) && is.null(from)) {
    cli::cli_abort(c(
      "A drawing sized by {.arg to} needs {.arg from} as well.",
      "i" = "Pass both corners as one range, {.val B2:H20}."
    ))
  }
  if (!is.null(from) && !is.null(to)) {
    f <- parse_cell_ref(from)
    t <- parse_cell_ref(to)
    sprintf(
      paste0(
        "<xdr:twoCellAnchor editAs=\"%s\"",
        ns_decl,
        ">",
        "<xdr:from><xdr:col>%d</xdr:col><xdr:colOff>0</xdr:colOff>",
        "<xdr:row>%d</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>",
        "<xdr:to><xdr:col>%d</xdr:col><xdr:colOff>0</xdr:colOff>",
        "<xdr:row>%d</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>",
        "%s<xdr:clientData/></xdr:twoCellAnchor>"
      ),
      edit_as,
      f$col,
      f$row,
      t$col,
      t$row,
      inner_xml
    )
  } else if (!is.null(from)) {
    f <- parse_cell_ref(from)
    sprintf(
      paste0(
        "<xdr:oneCellAnchor",
        ns_decl,
        ">",
        "<xdr:from><xdr:col>%d</xdr:col><xdr:colOff>0</xdr:colOff>",
        "<xdr:row>%d</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>",
        "<xdr:ext cx=\"%.0f\" cy=\"%.0f\"/>",
        "%s<xdr:clientData/></xdr:oneCellAnchor>"
      ),
      f$col,
      f$row,
      width * emu_per_in,
      height * emu_per_in,
      inner_xml
    )
  } else {
    sprintf(
      paste0(
        "<xdr:absoluteAnchor",
        ns_decl,
        ">",
        "<xdr:pos x=\"%.0f\" y=\"%.0f\"/>",
        "<xdr:ext cx=\"%.0f\" cy=\"%.0f\"/>",
        "%s<xdr:clientData/></xdr:absoluteAnchor>"
      ),
      left * emu_per_in,
      top * emu_per_in,
      width * emu_per_in,
      height * emu_per_in,
      inner_xml
    )
  }
}

# Build the default <c:chart>/<cx:chart> fragment placed inside
# <a:graphicData> of a drawing anchor, dispatching on graphic_uri.
default_chart_inner <- function(graphic_uri, chart_rid) {
  is_chartex <- identical(
    graphic_uri,
    ooxml_chart_uris("chartex")$graphic_uri
  )
  sprintf(
    paste0(
      "<%1$s:chart",
      " xmlns:%1$s=\"%2$s\"",
      " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"",
      " r:id=\"%3$s\"/>"
    ),
    if (is_chartex) "cx" else "c",
    graphic_uri,
    chart_rid
  )
}

#' @export
#' @title Drawing manager for xlsx sheets
#' @description R6 class that manages a drawing file for an xlsx
#' sheet. Used internally by [sheet_add_drawing()] methods.
#' @param package_dir path to the unpacked xlsx directory
#' @param sheet_obj a sheet R6 object
#' @param content_type a content_type R6 object
#' @param chart_rid relationship id of the chart (returned by
#' `add_chart_rel()`). Ignored when `chart_inner` is supplied
#' explicitly.
#' @param chart_basename filename of the chart XML
#' @param left,top top-left position in inches (fixed-position mode)
#' @param width,height size in inches
#' @param from,to Excel cell references like `"C4"` (1-based,
#' case-insensitive)
#' @param edit_as how Excel should treat the drawing when rows or
#' columns are resized: `"twoCell"` (move and size with cells, the
#' default), `"oneCell"` (move only) or `"absolute"` (neither). Only
#' meaningful when both `from` and `to` are supplied.
#' @keywords internal
xlsx_drawing <- R6Class(
  "xlsx_drawing",
  inherit = openxml_document,

  public = list(
    #' @description Create or reuse a drawing for a sheet.
    initialize = function(package_dir, sheet_obj, content_type) {
      super$initialize("xl/drawings")
      private$package_dir <- package_dir

      drawings_dir <- file.path(package_dir, "xl", "drawings")
      dir.create(drawings_dir, recursive = TRUE, showWarnings = FALSE)
      rels_dir <- file.path(drawings_dir, "_rels")
      dir.create(rels_dir, recursive = TRUE, showWarnings = FALSE)

      # check if sheet already has a drawing
      sheet_rels <- sheet_obj$rel_df()
      drawing_rel <- sheet_rels[
        grepl("drawing$", sheet_rels$type),
        ,
        drop = FALSE
      ]

      if (nrow(drawing_rel) > 0) {
        # reuse existing drawing
        drawing_target <- drawing_rel$target[1L]
        drawing_file <- file.path(
          package_dir,
          "xl",
          "worksheets",
          drawing_target
        )
        self$feed(normalizePath(drawing_file, mustWork = TRUE))
      } else {
        # create new drawing
        drawing_name <- next_part_name(drawings_dir, "drawing")
        drawing_file <- file.path(drawings_dir, drawing_name)

        drawing_xml <- paste0(
          "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>",
          "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\"",
          " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"/>"
        )
        writeLines(drawing_xml, drawing_file, useBytes = TRUE)
        self$feed(drawing_file)

        # add relationship from sheet to drawing
        next_id <- sheet_obj$relationship()$get_next_id()
        rid <- paste0("rId", next_id)
        sheet_obj$relationship()$add(
          id = rid,
          type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
          target = paste0("../drawings/", drawing_name)
        )

        # add <drawing r:id="rIdN"/> to sheet XML
        ns <- ssml_ns
        existing_drawing <- xml_find_first(
          sheet_obj$get(),
          "d1:drawing",
          ns = ns
        )
        if (inherits(existing_drawing, "xml_missing")) {
          drawing_ref <- read_xml(sprintf(
            "<drawing xmlns=\"%s\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"%s\"/>",
            ssml_uri,
            rid
          ))
          # at its place in the order of the schema: before legacyDrawing,
          # tableParts or extLst, whichever the sheet holds
          sibling <- worksheet_next_child(sheet_obj$get(), "drawing")
          if (!is.null(sibling)) {
            xml_add_sibling(sibling, drawing_ref, .where = "before")
          } else {
            xml_add_child(sheet_obj$get(), drawing_ref)
          }
        }
        sheet_obj$save()

        # content type
        partname <- paste0("/xl/drawings/", drawing_name)
        content_type$add_override(setNames(
          "application/vnd.openxmlformats-officedocument.drawing+xml",
          partname
        ))
      }
    },

    #' @description Place a chart on the sheet. The chart can be
    #'   positioned in three ways, matching Excel's own "Format
    #'   Picture" options:
    #'
    #'   * Move and size with cells (Excel's default): supply
    #'     `from` and `to` as cell references (e.g. `"B2"` and
    #'     `"H20"`). The chart spans those two cells and follows them
    #'     when rows/columns are inserted or resized.
    #'   * Move but don't size with cells: supply `from` only.
    #'     The chart anchors to that cell with the size set by
    #'     `width`/`height`.
    #'   * Fixed position: leave `from` and `to` `NULL`. The
    #'     chart is placed at `left`/`top` with size `width`/`height`,
    #'     independent of cell layout.
    #' @param graphic_uri chart family URI; defaults to the classic
    #'   chart family. Use [ooxml_chart_uris()] to obtain the value
    #'   for the chartEx family.
    #' @param chart_inner advanced. XML fragment referencing the chart
    #'   part. Leave `NULL` to let the method build the right reference
    #'   from `graphic_uri`.
    add_chart_anchor = function(
      chart_rid,
      left = 1,
      top = 1,
      width = 6,
      height = 4,
      from = NULL,
      to = NULL,
      edit_as = c("twoCell", "oneCell", "absolute"),
      graphic_uri = ooxml_chart_uris("drawingml")$graphic_uri,
      chart_inner = NULL
    ) {
      edit_as <- match.arg(edit_as)
      nv_id <- private$next_shape_id()
      if (is.null(chart_inner)) {
        chart_inner <- default_chart_inner(graphic_uri, chart_rid)
      }
      frame_xml <- sprintf(
        paste0(
          "<xdr:graphicFrame macro=\"\">",
          "<xdr:nvGraphicFramePr>",
          "<xdr:cNvPr id=\"%d\" name=\"Chart %d\"/>",
          "<xdr:cNvGraphicFramePr/>",
          "</xdr:nvGraphicFramePr>",
          "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>",
          "<a:graphic><a:graphicData uri=\"%s\">%s</a:graphicData></a:graphic>",
          "</xdr:graphicFrame>"
        ),
        nv_id,
        nv_id,
        graphic_uri,
        chart_inner
      )
      private$place(
        frame_xml,
        from = from,
        to = to,
        edit_as = edit_as,
        left = left,
        top = top,
        width = width,
        height = height
      )
    },

    #' @description Register a chart part with the drawing. Returns
    #'   the relationship id, to be passed to `add_chart_anchor()`.
    #' @param rel_type chart family relationship type; defaults to the
    #'   classic chart family. Use [ooxml_chart_uris()] to obtain the
    #'   value for the chartEx family.
    add_chart_rel = function(
      chart_basename,
      rel_type = ooxml_chart_uris("drawingml")$rel_type
    ) {
      private$add_rel(rel_type, paste0("../charts/", chart_basename))
    },

    #' @description Add a relationship from the drawing to a media image.
    #' @param image_basename filename (without directory) of the image
    #'   sitting in `xl/media/`.
    add_image_rel = function(image_basename) {
      target <- paste0("../media/", image_basename)
      # an image already referenced (named by its content) keeps its
      # relationship: relationship$add() does not declare a target twice
      known <- self$rel_df()
      if (target %in% known$target) {
        return(known$id[match(target, known$target)])
      }
      private$add_rel(
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        target
      )
    },

    #' @description Place an image on the sheet. Positioning works
    #'   the same way as `add_chart_anchor()`: supply `from` and `to`
    #'   to move and size with cells, `from` only to move (but not
    #'   resize) with cells, or leave both `NULL` for a fixed position.
    #' @param image_rid relationship id of the image (returned by
    #'   `add_image_rel()`)
    #' @param alt alternative text
    add_image_anchor = function(
      image_rid,
      left = 1,
      top = 1,
      width = 2,
      height = 2,
      from = NULL,
      to = NULL,
      edit_as = c("twoCell", "oneCell", "absolute"),
      alt = ""
    ) {
      edit_as <- match.arg(edit_as)
      nv_id <- private$next_shape_id()
      pic_xml <- sprintf(
        paste0(
          "<xdr:pic>",
          "<xdr:nvPicPr>",
          "<xdr:cNvPr id=\"%d\" name=\"Picture %d\" descr=\"%s\"/>",
          "<xdr:cNvPicPr/>",
          "</xdr:nvPicPr>",
          "<xdr:blipFill>",
          "<a:blip r:embed=\"%s\"/>",
          "<a:stretch><a:fillRect/></a:stretch>",
          "</xdr:blipFill>",
          "<xdr:spPr>",
          "<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></a:xfrm>",
          "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>",
          "</xdr:spPr>",
          "</xdr:pic>"
        ),
        nv_id,
        nv_id,
        htmlEscapeCopy(alt, attribute = TRUE),
        image_rid
      )
      private$place(
        pic_xml,
        from = from,
        to = to,
        edit_as = edit_as,
        left = left,
        top = top,
        width = width,
        height = height
      )
    },

    #' @description Place a text box (no fill, no line) on the sheet.
    #'   Positioning works the same way as `add_chart_anchor()`.
    #' @param paragraphs_xml DrawingML paragraphs (`a:p` elements, as
    #'   written by `to_pml()`), in one string.
    add_textbox_anchor = function(
      paragraphs_xml,
      left = 1,
      top = 1,
      width = 3,
      height = 1,
      from = NULL,
      to = NULL,
      edit_as = c("twoCell", "oneCell", "absolute")
    ) {
      edit_as <- match.arg(edit_as)
      nv_id <- private$next_shape_id()
      sp_xml <- sprintf(
        paste0(
          "<xdr:sp macro=\"\" textlink=\"\">",
          "<xdr:nvSpPr>",
          "<xdr:cNvPr id=\"%d\" name=\"TextBox %d\"/>",
          "<xdr:cNvSpPr txBox=\"1\"/>",
          "</xdr:nvSpPr>",
          "<xdr:spPr>",
          "<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></a:xfrm>",
          "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>",
          "<a:noFill/><a:ln><a:noFill/></a:ln>",
          "</xdr:spPr>",
          "<xdr:txBody>",
          "<a:bodyPr wrap=\"none\" rtlCol=\"0\" anchor=\"t\"/>",
          "<a:lstStyle/>%s",
          "</xdr:txBody>",
          "</xdr:sp>"
        ),
        nv_id,
        nv_id,
        paragraphs_xml
      )
      private$place(
        sp_xml,
        from = from,
        to = to,
        edit_as = edit_as,
        left = left,
        top = top,
        width = width,
        height = height
      )
    }
  ),

  private = list(
    package_dir = NULL,

    # an object wrapped in its anchor, added to the drawing
    place = function(inner_xml, from, to, edit_as, left, top, width, height) {
      anchor_xml <- build_anchor_xml(
        inner_xml,
        from = from,
        to = to,
        edit_as = edit_as,
        left = left,
        top = top,
        width = width,
        height = height
      )
      xml_add_child(self$get(), read_xml(anchor_xml))
      self$save()
      self
    },

    # a relationship from the drawing, its id returned
    add_rel = function(type, target) {
      rid <- paste0("rId", self$relationship()$get_next_id())
      self$relationship()$add(id = rid, type = type, target = target)
      self$save()
      rid
    },

    next_shape_id = function() {
      nodes <- xml_find_all(
        self$get(),
        "//xdr:cNvPr",
        ns = c(
          xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
        )
      )
      if (length(nodes) == 0L) {
        return(2L)
      }
      max(as.integer(xml_attr(nodes, "id"))) + 1L
    }
  )
)

#' @export
#' @title Add a drawing to an Excel sheet
#' @description Add a picture, a plot or a text box to a sheet. What can be
#' added:
#' - [external_img()]: an image file (PNG, JPEG, GIF, ...) copied into
#'   the workbook and placed on the sheet.
#' - `gg`: a ggplot object rendered to PNG via `ragg::agg_png()` and
#'   embedded via the `external_img` path. Extra arguments: `res`
#'   (default 300 ppi), `alt_text` (auto-detected via
#'   `ggplot2::get_alt_text()` when empty), `scale` (same semantics as
#'   `ggplot2::ggsave()`).
#'
#' The drawing can be positioned in three ways, matching Excel's own
#' "Format Picture" options:
#' - Fixed position (default): pass `left` / `top` and
#'   `width` / `height` in inches. The drawing stays put when rows or
#'   columns are inserted/resized.
#' - Move and size with cells (Excel's default): pass
#'   `anchor = "B2:H20"` (a cell range). The drawing spans those two
#'   cells and follows them.
#' - Move but don't size with cells: pass `anchor = "B2"`
#'   (a single cell). The drawing anchors to that cell, keeping the
#'   size set by `width` / `height`.
#'
#' A paragraph made with [fpar()], or a [block_list()] of paragraphs, is
#' added in a text box. This is the way to add equations made with
#' [run_equation()] to a workbook: 'Excel' does not accept equations in
#' cells. When the paragraphs only contain equations, the default `width`
#' and `height` are computed from the size of the equations; otherwise they
#' are 3 and 1 inches.
#'
#' Additional methods for `ms_chart` and `dml` are provided by the
#' extension packages 'mschart' and 'rvg'.
#'
#' Use [sheet_write_data()] to write data into the sheet before or
#' after adding a drawing.
#' @param x rxlsx object created by [read_xlsx()]
#' @param value object to add (dispatched to the appropriate method)
#' @param sheet sheet name (must already exist, see [add_sheet()])
#' @param ... method-specific arguments. Common across `external_img`
#'   and `gg` methods: `left` / `top` (fixed-position top-left in
#'   inches, default `(1, 1)`), `width` / `height` (size in inches),
#'   `anchor` (cell reference like `"B2"` or `"B2:H20"`, see
#'   description), `edit_as` (one of `"twoCell"`, `"oneCell"`,
#'   `"absolute"`; how Excel treats the drawing when rows/columns are
#'   resized — only meaningful with a cell range `anchor`). The `gg`
#'   method also accepts `res` (ppi, default 300), `alt_text`
#'   (auto-detected via `ggplot2::get_alt_text()` if empty) and
#'   `scale` (passed to [ragg::agg_png()]).
#' @return the rxlsx object (invisibly)
#' @examples
#' img <- system.file("extdata", "example.png", package = "officer")
#' if (nzchar(img) && file.exists(img)) {
#'   x <- read_xlsx()
#'   x <- add_sheet(x, label = "pics")
#'   x <- sheet_add_drawing(
#'     x, sheet = "pics",
#'     value = external_img(img, width = 2, height = 2)
#'   )
#'   print(x, target = tempfile(fileext = ".xlsx"))
#' }
#'
#' if (requireNamespace("ggplot2", quietly = TRUE)) {
#'   gg <- ggplot2::ggplot(iris, ggplot2::aes(Sepal.Length, Sepal.Width)) +
#'     ggplot2::geom_point()
#'   x <- read_xlsx()
#'   x <- add_sheet(x, label = "plots")
#'   x <- sheet_add_drawing(x, value = gg, sheet = "plots",
#'                          width = 4, height = 3)
#'   print(x, target = tempfile(fileext = ".xlsx"))
#' }
#' @seealso [read_xlsx()], [add_sheet()], [sheet_write_data()]
sheet_add_drawing <- function(x, value, sheet, ...) {
  UseMethod("sheet_add_drawing", value)
}

#' @export
#' @method sheet_add_drawing external_img
sheet_add_drawing.external_img <- function(
  x,
  value,
  sheet,
  left = 1,
  top = 1,
  width = NULL,
  height = NULL,
  anchor = NULL,
  edit_as = c("twoCell", "oneCell", "absolute"),
  ...
) {
  chkDots(...)
  edit_as <- match.arg(edit_as)
  ft <- parse_anchor(anchor)
  check_write_target(x, sheet)

  dims <- attr(value, "dims")
  if (is.null(width)) {
    width <- dims$width[1]
  }
  if (is.null(height)) {
    height <- dims$height[1]
  }
  alt <- attr(value, "alt") %||% ""

  src <- as.character(value)[1]
  if (!file.exists(src)) {
    cli::cli_abort("Image file {.path {src}} does not exist.")
  }

  # copy image to xl/media/ with a unique name (file.copy overwrites
  # if the destination already exists)
  media_dir <- file.path(x$package_dir, "xl", "media")
  dir.create(media_dir, showWarnings = FALSE, recursive = TRUE)
  ext <- tolower(tools::file_ext(src))
  known <- c(
    "png",
    "jpg",
    "jpeg",
    "gif",
    "bmp",
    "svg",
    "emf",
    "wmf",
    "tif",
    "tiff"
  )
  if (!ext %in% known) {
    # a name that says nothing of the image: its first bytes do; an image
    # named .png that holds a JPEG is declared as what it is not
    ext <- image_format_from_header(src)
    if (is.na(ext)) {
      cli::cli_abort(c(
        "The format of the image {.path {src}} is not recognised.",
        "x" = "Its name has no known extension and its first bytes are not those of a PNG, a JPEG, a GIF or a BMP.",
        "i" = "Name the file with the extension of its format, as {.file image.png}."
      ))
    }
  }
  # named by its content, as in 'Word' documents: the same image gives the
  # same file, and a workbook written twice is the same workbook
  target_path <- file.path(
    media_dir,
    paste0(as.character(sha1(file(src))), ".", ext)
  )
  file.copy(src, target_path, overwrite = TRUE)

  sheet_obj <- sheet_object(x, sheet)
  drawing <- xlsx_drawing$new(x$package_dir, sheet_obj, x$content_type)

  image_rid <- drawing$add_image_rel(basename(target_path))
  drawing$add_image_anchor(
    image_rid = image_rid,
    left = left,
    top = top,
    width = width,
    height = height,
    from = ft$from,
    to = ft$to,
    edit_as = edit_as,
    alt = alt
  )

  invisible(x)
}

#' @export
#' @method sheet_add_drawing gg
sheet_add_drawing.gg <- function(
  x,
  value,
  sheet,
  left = 1,
  top = 1,
  width = 6,
  height = 4,
  anchor = NULL,
  edit_as = c("twoCell", "oneCell", "absolute"),
  res = 300,
  alt_text = "",
  scale = 1,
  ...
) {
  edit_as <- match.arg(edit_as)
  rlang::check_installed("ggplot2", reason = "to draw a plot.")
  stop_if_not_class(value, "gg", arg = "value")

  file <- tempfile(fileext = ".png")
  ragg::agg_png(
    filename = file,
    width = width,
    height = height,
    units = "in",
    res = res,
    scaling = scale,
    background = "transparent",
    ...
  )
  print(value)
  dev.off()
  on.exit(unlink(file), add = TRUE)

  if (is.null(alt_text) || !nzchar(alt_text)) {
    alt_text <- ggplot2::get_alt_text(value)
    if (is.null(alt_text)) alt_text <- ""
  }

  sheet_add_drawing(
    x,
    external_img(file, width = width, height = height, alt = alt_text),
    sheet = sheet,
    left = left,
    top = top,
    anchor = anchor,
    edit_as = edit_as
  )
}

#' @export
#' @method sheet_add_drawing fpar
sheet_add_drawing.fpar <- function(
  x,
  value,
  sheet,
  left = 1,
  top = 1,
  width = NULL,
  height = NULL,
  anchor = NULL,
  edit_as = c("twoCell", "oneCell", "absolute"),
  ...
) {
  sheet_add_drawing(
    x,
    value = block_list(value),
    sheet = sheet,
    left = left,
    top = top,
    width = width,
    height = height,
    anchor = anchor,
    edit_as = edit_as,
    ...
  )
}

#' @export
#' @method sheet_add_drawing block_list
sheet_add_drawing.block_list <- function(
  x,
  value,
  sheet,
  left = 1,
  top = 1,
  width = NULL,
  height = NULL,
  anchor = NULL,
  edit_as = c("twoCell", "oneCell", "absolute"),
  ...
) {
  chkDots(...)
  edit_as <- match.arg(edit_as)
  ft <- parse_anchor(anchor)
  check_write_target(x, sheet)
  is_fpar <- vapply(value, inherits, NA, what = "fpar")
  if (!all(is_fpar)) {
    cli::cli_abort(
      "A text box can only contain paragraphs made with {.fn fpar}."
    )
  }

  size <- equation_textbox_size(value)
  if (is.null(width)) {
    width <- if (is.null(size)) 3 else size$width
  }
  if (is.null(height)) {
    height <- if (is.null(size)) 1 else size$height
  }

  sheet_obj <- sheet_object(x, sheet)
  drawing <- xlsx_drawing$new(x$package_dir, sheet_obj, x$content_type)
  paragraphs <- vapply(value, to_pml, FUN.VALUE = "")
  drawing$add_textbox_anchor(
    paste0(paragraphs, collapse = ""),
    left = left,
    top = top,
    width = width,
    height = height,
    from = ft$from,
    to = ft$to,
    edit_as = edit_as
  )

  invisible(x)
}

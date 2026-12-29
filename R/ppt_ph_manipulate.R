get_shape_id <- function(
  x,
  type = NULL,
  id = NULL,
  ph_label = NULL,
  call = parent.frame()
) {
  slsmry <- slide_summary(x)

  if (is.null(ph_label)) {
    quoi <- "type"
    cherche <- type
    sel <- which(slsmry$type %in% type)
  } else {
    quoi <- "label"
    cherche <- ph_label
    sel <- which(slsmry$ph_label %in% ph_label)
  }
  dispo <- unique(if (is.null(ph_label)) slsmry$type else slsmry$ph_label)

  if (length(sel) < 1) {
    stop_no_shape(quoi, cherche, dispo, call = call)
  }
  combien <- length(sel)
  sel <- sel[id]
  if (sum(is.finite(sel)) != 1) {
    stop_no_shape_at_id(quoi, cherche, id, combien, call = call)
  }
  slsmry$id[sel]
}

# What the slide holds comes from slide_summary(), already at hand two lines
# above. A search value that is NULL or not a string is named as such rather
# than pasted into the sentence, where it would leave a hole.
stop_no_shape <- function(quoi, cherche, dispo, call = parent.frame()) {
  cli::cli_abort(
    c(
      "Cannot find a shape with this {quoi}.",
      "x" = if (!is.character(cherche) || length(cherche) != 1L) {
        "Expected a single string but got {.obj_type_friendly {cherche}}."
      } else {
        "The slide holds no shape with {quoi} {.val {cherche}}."
      },
      # ph_with() takes location = ph_location_type(...), ph_remove() takes
      # type = "body": passing one for the other is an easy mistake.
      "i" = if (inherits(cherche, c("location_type", "location_str"))) {
        "{.fn officer::ph_with} takes {.arg location}; this one takes {.arg type} or {.arg ph_label}, as a string."
      },
      "i" = if (length(dispo)) {
        "It holds: {.val {dispo}}."
      } else {
        "The slide holds no shape at all."
      },
      "i" = "{.fn officer::slide_summary} lists them."
    ),
    call = call
  )
}

stop_no_shape_at_id <- function(
  quoi,
  cherche,
  id,
  combien,
  call = parent.frame()
) {
  cli::cli_abort(
    c(
      "Cannot find a shape with this {quoi} and this {.arg id}.",
      "x" = if (is.null(id) || !length(id)) {
        "{.arg id} is {.code NULL}, and one shape must be named."
      } else if (!is.numeric(id) || length(id) != 1L) {
        "Expected a single number but got {.obj_type_friendly {id}}."
      } else {
        "{.arg id} is {.val {id}}, and {.val {cherche}} names {combien} shape{?s}."
      },
      "i" = "An {.arg id} runs from 1 to {combien} among the shapes of that {quoi}."
    ),
    call = call
  )
}


#' @export
#' @title Remove a shape
#' @description Remove a shape in a slide.
#' @param x an rpptx object
#' @param type placeholder type
#' @param id placeholder index (integer) for a duplicated type. This is to be used when a placeholder
#' type is not unique in the layout of the current slide, e.g. two placeholders with type 'body'. To
#' add onto the first, use `id = 1` and `id = 2` for the second one.
#' Values can be read from [slide_summary()].
#' @param ph_label label associated to the placeholder. Use column
#' `ph_label` of result returned by [slide_summary()].
#' If used, `type` and `id` are ignored.
#' @param id_chr deprecated.
#' @examples
#' fileout <- tempfile(fileext = ".pptx")
#' dummy_fun <- function(doc) {
#'   doc <- add_slide(doc,
#'     layout = "Two Content",
#'     master = "Office Theme"
#'   )
#'   doc <- ph_with(
#'     x = doc, value = "Un titre",
#'     location = ph_location_type(type = "title")
#'   )
#'   doc <- ph_with(
#'     x = doc, value = "Un corps 1",
#'     location = ph_location_type(type = "body", id = 1)
#'   )
#'   doc <- ph_with(
#'     x = doc, value = "Un corps 2",
#'     location = ph_location_type(type = "body", id = 2)
#'   )
#'   doc
#' }
#' doc <- read_pptx()
#' for (i in 1:3) {
#'   doc <- dummy_fun(doc)
#' }
#'
#' doc <- on_slide(doc, index = 1)
#' doc <- ph_remove(x = doc, type = "title")
#'
#' doc <- on_slide(doc, index = 2)
#' doc <- ph_remove(x = doc, type = "body", id = 2)
#'
#' doc <- on_slide(doc, index = 3)
#' doc <- ph_remove(x = doc, type = "body", id = 1)
#'
#' print(doc, target = fileout)
#' @family functions for placeholders manipulation
#' @seealso [ph_with()]
ph_remove <- function(
  x,
  type = "body",
  id = 1,
  ph_label = NULL,
  id_chr = NULL
) {
  slide <- x$slide$get_slide(x$cursor)
  office_id <- get_shape_id(x, type = type, id = id, ph_label = ph_label)
  current_elt <- xml_find_first(
    slide$get(),
    sprintf("p:cSld/p:spTree/*[*/p:cNvPr[@id='%s']]", office_id)
  )
  xml_remove(current_elt)

  x
}


#' @export
#' @title Slide link to a shape
#' @description Add slide link to a shape in the current slide.
#' @inheritParams ph_remove
#' @param slide_index slide index to reach
#' @examples
#' fileout <- tempfile(fileext = ".pptx")
#' loc_title <- ph_location_type(type = "title")
#' doc <- read_pptx()
#' doc <- add_slide(doc, "Title and Content")
#' doc <- ph_with(x = doc, "Un titre 1", location = loc_title)
#' doc <- add_slide(doc, "Title and Content")
#' doc <- ph_with(x = doc, "Un titre 2", location = loc_title)
#' doc <- on_slide(doc, 1)
#' slide_summary(doc) # read column ph_label here
#' doc <- ph_slidelink(x = doc, ph_label = "Title 1", slide_index = 2)
#'
#' print(doc, target = fileout)
#' @family functions for placeholders manipulation
#' @seealso [ph_with()]
ph_slidelink <- function(
  x,
  type = "body",
  id = 1,
  id_chr = NULL,
  ph_label = NULL,
  slide_index
) {
  slide <- x$slide$get_slide(x$cursor)
  office_id <- get_shape_id(x, type = type, id = id, ph_label = ph_label)
  current_elt <- xml_find_first(
    slide$get(),
    sprintf(
      "p:cSld/p:spTree/*[p:nvSpPr/p:cNvPr[@id='%s']]|p:cSld/p:spTree/*[p:nvPicPr/p:cNvPr[@id='%s']]",
      office_id,
      office_id
    )
  )

  # declare slide ref in relationships
  slide_name <- x$slide$names()[slide_index]
  slide$reference_slide(slide_name)
  rel_df <- slide$rel_df()
  id <- rel_df[rel_df$target == slide_name, "id"]

  # add hlinkClick
  if (xml_name(current_elt) %in% "pic") {
    cnvpr <- xml_child(current_elt, "p:nvPicPr/p:cNvPr")
  } else {
    cnvpr <- xml_child(current_elt, "p:nvSpPr/p:cNvPr")
  }
  str_ <- "<a:hlinkClick xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"%s\" action=\"ppaction://hlinksldjump\"/>"
  str_ <- sprintf(str_, id)
  xml_remove(xml_find_all(cnvpr, "a:hlinkClick"))
  xml_add_child(cnvpr, as_xml_document(str_), .where = 0)

  x
}


#' @export
#' @title Hyperlink a shape
#' @description Add hyperlink to a shape in the current slide.
#' @inheritParams ph_remove
#' @param href hyperlink (do not forget http or https prefix)
#' @examples
#' fileout <- tempfile(fileext = ".pptx")
#' loc_manual <- ph_location(bg = "red", newlabel = "mytitle")
#' doc <- read_pptx()
#' doc <- add_slide(doc, "Title and Content")
#' doc <- ph_with(x = doc, "Un titre 1", location = loc_manual)
#' slide_summary(doc) # read column ph_label here
#' doc <- ph_hyperlink(
#'   x = doc, ph_label = "mytitle",
#'   href = "https://cran.r-project.org"
#' )
#'
#' print(doc, target = fileout)
#' @family functions for placeholders manipulation
#' @seealso [ph_with()]
ph_hyperlink <- function(
  x,
  type = "body",
  id = 1,
  id_chr = NULL,
  ph_label = NULL,
  href
) {
  slide <- x$slide$get_slide(x$cursor)
  office_id <- get_shape_id(x, type = type, id = id, ph_label = ph_label)
  current_elt <- xml_find_first(
    slide$get(),
    sprintf(
      "p:cSld/p:spTree/*[p:nvSpPr/p:cNvPr[@id='%s']]|p:cSld/p:spTree/*[p:nvPicPr/p:cNvPr[@id='%s']]",
      office_id,
      office_id
    )
  )

  # add hlinkClick
  if (xml_name(current_elt) %in% "pic") {
    cnvpr <- xml_child(current_elt, "p:nvPicPr/p:cNvPr")
  } else {
    cnvpr <- xml_child(current_elt, "p:nvSpPr/p:cNvPr")
  }
  str_ <- "<a:hlinkClick xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"%s\"/>"
  str_ <- sprintf(str_, href)
  xml_remove(xml_find_all(cnvpr, "a:hlinkClick"))
  xml_add_child(cnvpr, as_xml_document(str_), .where = 0)
  x
}

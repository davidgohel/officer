#' @export
#' @title transform an xml string with images references
#' @description This function is useless now, as the processing of images
#' is automated when using [print.rdocx()].
#' @param x an rdocx object
#' @param str wml string
#' @family functions for officer extensions
#' @keywords internal
wml_link_images <- function(x, str) {
  str
}

# by capturing the path, we are making 'unique' new image names.
#' @importFrom openssl sha1
fake_newname <- function(filename) {
  which_files <- grepl("\\.[a-zA-Z0-9]+$", filename)
  file_type <- gsub("(.*)(\\.[a-zA-Z0-9]+)$", "\\2", filename[which_files])
  dest_basename <- sapply(filename[which_files], function(z) {
    as.character(sha1(file(z)))
  })
  dest_basename <- paste0(dest_basename, file_type)
  x <- filename
  x[which_files] <- dest_basename
  x
}

process_images <- function(
  doc_obj,
  relationships,
  package_dir,
  media_dir = "word/media",
  media_rel_dir = "media"
) {
  hl_nodes <- xml_find_all(
    doc_obj$get(),
    "/descendant::a:blip[@r:embed]|/descendant::asvg:svgBlip[@r:embed]",
    ns = c(
      "a" = "http://schemas.openxmlformats.org/drawingml/2006/main",
      "asvg" = "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
      "r" = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    )
  )
  # an id that is already the id of a relationship is kept, whatever its
  # form: Word and PowerPoint also write ids such as "R5c1e9f0a2b3d4e6f"
  embeds <- xml_attr(hl_nodes, "embed")
  which_to_add <- hl_nodes[
    !grepl("^rId[0-9]+$", embeds) & !embeds %in% relationships$get_ids()
  ]
  hl_ref <- unique(xml_attr(which_to_add, "embed"))
  for (i in seq_along(hl_ref)) {
    dest_basename <- fake_newname(hl_ref[i])
    img_path <- file.path(package_dir, media_dir)
    if (!file.exists(file.path(img_path, dest_basename))) {
      dir.create(img_path, recursive = TRUE, showWarnings = FALSE)
      file.copy(from = hl_ref[i], to = file.path(img_path, dest_basename))
    }
    if (
      !file.path(media_rel_dir, dest_basename) %in%
        relationships$get_data()$target
    ) {
      rid <- sprintf("rId%.0f", relationships$get_next_id())
      relationships$add(
        id = rid,
        type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        target = file.path(media_rel_dir, dest_basename)
      )
    } else {
      reldf <- relationships$get_data()
      rid <- reldf$id[basename(reldf$target) %in% dest_basename]
    }
    which_match_id <- grepl(
      dest_basename,
      fake_newname(xml_attr(which_to_add, "embed")),
      fixed = TRUE
    )
    xml_attr(which_to_add[which_match_id], "r:embed") <- rep(
      rid,
      sum(which_match_id)
    )
  }
}

process_docx_poured <- function(
  doc_obj,
  relationships,
  content_type,
  package_dir,
  media_dir = "word"
) {
  hl_nodes <- xml_find_all(
    doc_obj$get(),
    "/descendant::w:altChunk[@r:id]",
    ns = c(
      "w" = "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "r" = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    )
  )

  # an id that is already the id of a relationship is kept, whatever its form
  ids <- xml_attr(hl_nodes, "id")
  which_to_add <- hl_nodes[
    !grepl("^rId[0-9]+$", ids) & !ids %in% relationships$get_ids()
  ]
  hl_ref <- unique(xml_attr(which_to_add, "id"))
  for (i in seq_along(hl_ref)) {
    rid <- sprintf("rId%.0f", relationships$get_next_id())

    file.copy(
      from = hl_ref[i],
      to = file.path(package_dir, media_dir, basename(hl_ref[i]))
    )

    relationships$add(
      id = rid,
      type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk",
      target = basename(hl_ref[i])
    )
    content_type$add_override(
      setNames(
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
        paste0("/", media_dir, "/", basename(hl_ref[i]))
      )
    )

    which_match_id <- grepl(
      hl_ref[i],
      xml_attr(which_to_add, "id"),
      fixed = TRUE
    )
    xml_attr(which_to_add[which_match_id], "r:id") <- rep(
      rid,
      sum(which_match_id)
    )
  }
}

#' @importFrom xml2 xml_remove as_xml_document xml_parent xml_child
process_links <- function(doc_obj, type = "wml") {
  rel <- doc_obj$relationship()
  if ("wml" %in% type) {
    hl_nodes <- xml_find_all(doc_obj$get(), "/descendant::w:hyperlink[@r:id]")
  } else {
    hl_nodes <- xml_find_all(doc_obj$get(), "/descendant::a:hlinkClick[@r:id]")
  }
  # an id that is already the id of a relationship is kept, whatever its
  # form: Word and PowerPoint also write ids such as "Ra88d5b3b687d4616"
  ids <- xml_attr(hl_nodes, "id")
  which_to_add <- hl_nodes[!grepl("^rId[0-9]+$", ids) & !ids %in% rel$get_ids()]
  hl_ref <- unique(xml_attr(which_to_add, "id"))
  for (i in seq_along(hl_ref)) {
    rid <- sprintf("rId%.0f", rel$get_next_id())

    rel$add(
      id = rid,
      type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
      target = officer_url_decode(hl_ref[i]),
      target_mode = "External"
    )

    which_match_id <- grepl(
      hl_ref[i],
      xml_attr(which_to_add, "id"),
      fixed = TRUE
    )
    xml_attr(which_to_add[which_match_id], "r:id") <- rep(
      rid,
      sum(which_match_id)
    )
  }
}

process_list_markers <- function(xml_str, package_dir) {
  marker_pattern <- "officer-list-(bullet|decimal)-[a-f0-9-]+"
  has_markers <- grepl(marker_pattern, xml_str)
  if (!any(has_markers)) {
    return(xml_str)
  }

  all_markers <- regmatches(
    xml_str[has_markers],
    gregexpr(marker_pattern, xml_str[has_markers])
  )
  unique_markers <- unique(unlist(all_markers))

  numbering_file <- file.path(package_dir, "word", "numbering.xml")
  if (!file.exists(numbering_file)) {
    cli::cli_abort("numbering.xml not found in {.file {package_dir}}")
  }
  numbering_doc <- read_xml(numbering_file)
  ns_w <- "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

  abstract_nums <- xml_find_all(
    numbering_doc,
    "w:abstractNum",
    ns = c(w = ns_w)
  )
  nums <- xml_find_all(numbering_doc, "w:num", ns = c(w = ns_w))
  next_abstract_id <- if (length(abstract_nums) > 0) {
    max(as.integer(xml_attr(abstract_nums, "abstractNumId"))) + 1L
  } else {
    0L
  }
  next_num_id <- if (length(nums) > 0) {
    max(as.integer(xml_attr(nums, "numId"))) + 1L
  } else {
    1L
  }

  for (marker in unique_markers) {
    list_type <- sub("officer-list-(bullet|decimal)-.*", "\\1", marker)
    abstract_xml <- build_abstract_num_xml(
      next_abstract_id,
      list_type,
      ns_w
    )
    num_xml <- sprintf(
      paste0(
        '<w:num xmlns:w="%s" w:numId="%d">',
        '<w:abstractNumId w:val="%d"/></w:num>'
      ),
      ns_w,
      next_num_id,
      next_abstract_id
    )

    # `CT_Numbering` is a sequence: every `w:abstractNum` comes before every
    # `w:num`, itself before `w:numIdMacAtCleanup`. Appending the new nodes at
    # the end of the part would break that order, and Word then silently
    # discards the numbering definitions of the whole document - the numbered
    # heading styles of a template lose their numbers.
    abstract_node <- read_xml(abstract_xml)
    first_num <- xml_find_first(numbering_doc, "w:num", ns = c(w = ns_w))
    if (inherits(first_num, "xml_missing")) {
      xml_add_child(numbering_doc, abstract_node)
    } else {
      xml_add_sibling(first_num, abstract_node, .where = "before")
    }

    num_node <- read_xml(num_xml)
    cleanup <- xml_find_first(
      numbering_doc,
      "w:numIdMacAtCleanup",
      ns = c(w = ns_w)
    )
    if (inherits(cleanup, "xml_missing")) {
      xml_add_child(numbering_doc, num_node)
    } else {
      xml_add_sibling(cleanup, num_node, .where = "before")
    }

    xml_str <- gsub(
      marker,
      as.character(next_num_id),
      xml_str,
      fixed = TRUE
    )

    next_abstract_id <- next_abstract_id + 1L
    next_num_id <- next_num_id + 1L
  }

  write_xml(numbering_doc, numbering_file)
  xml_str
}

build_abstract_num_xml <- function(abstract_num_id, list_type, ns_w) {
  levels <- vapply(
    0:8,
    function(ilvl) {
      indent_left <- 360L * (ilvl + 1L)
      if (list_type == "bullet") {
        bullets <- c(
          "\u2022",
          "\u25E6",
          "\u2013",
          "\u2022",
          "\u25E6",
          "\u2013",
          "\u2022",
          "\u25E6",
          "\u2013"
        )
        sprintf(
          paste0(
            '<w:lvl w:ilvl="%d">',
            '<w:numFmt w:val="bullet"/>',
            '<w:lvlText w:val="%s"/>',
            '<w:lvlJc w:val="left"/>',
            '<w:pPr><w:ind w:left="%d" w:hanging="360"/></w:pPr>',
            '</w:lvl>'
          ),
          ilvl,
          bullets[ilvl + 1L],
          indent_left
        )
      } else {
        sprintf(
          paste0(
            '<w:lvl w:ilvl="%d">',
            '<w:start w:val="1"/>',
            '<w:numFmt w:val="decimal"/>',
            '<w:lvlText w:val="%%%d."/>',
            '<w:lvlJc w:val="left"/>',
            '<w:pPr><w:ind w:left="%d" w:hanging="360"/></w:pPr>',
            '</w:lvl>'
          ),
          ilvl,
          ilvl + 1L,
          indent_left
        )
      }
    },
    character(1L)
  )

  sprintf(
    paste0(
      '<w:abstractNum xmlns:w="%s" w:abstractNumId="%d">',
      '<w:multiLevelType w:val="multilevel"/>%s',
      '</w:abstractNum>'
    ),
    ns_w,
    abstract_num_id,
    paste0(levels, collapse = "")
  )
}

update_hf_list <- function(part_list = list(), type = "header", package_dir) {
  files <- list.files(
    path = file.path(package_dir, "word"),
    pattern = sprintf("^%s[0-9]*.xml$", type)
  )
  files <- files[!basename(files) %in% names(part_list)]
  if (type %in% "header") {
    cursor <- "/w:hdr/*[1]"
    body_xpath <- "/w:hdr"
  } else {
    cursor <- "/w:ftr/*[1]"
    body_xpath <- "/w:ftr"
  }

  new_list <- lapply(files, function(x) {
    docx_part$new(
      path = package_dir,
      main_file = x,
      cursor = cursor,
      body_xpath = body_xpath
    )
  })
  names(new_list) <- basename(files)
  append(part_list, new_list)
}

#' @export
#' @title Remove unused media from a document
#' @description The function will scan the media
#' directory and delete images that are not used
#' anymore. This function is to be used when images
#' have been replaced many times.
#' @param x `rdocx` or `rpptx` object
#' @param warn_user TRUE to make sure users are warned when
#' using this function that will be un-exported in a next
#' version
#' @keywords internal
sanitize_images <- function(x, warn_user = TRUE) {
  if (warn_user) {
    cli::cli_warn(
      c(
        "!" = "Function {.fn sanitize_images} will be removed soon. You should remove calls to {.fn sanitize_images}.",
        "i" = "Instead the function is run before saving the document to a file."
      )
    )
  }

  if (inherits(x, "rdocx")) {
    image_files <- c()
    all_docs <- append(x$headers, x$footers)
    all_docs[[length(all_docs) + 1]] <- x$doc_obj
    all_docs[[length(all_docs) + 1]] <- x$footnotes

    for (doc_part in all_docs) {
      suppressWarnings({
        blip_nodes <- xml_find_all(
          doc_part$get(),
          "/descendant::a:blip[@r:embed]|/descendant::asvg:svgBlip[@r:embed]",
          ns = c(
            "a" = "http://schemas.openxmlformats.org/drawingml/2006/main",
            "asvg" = "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
            "r" = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
          )
        )
        # VML images (e.g. OLE object previews) reference their media through <v:imagedata>, not <a:blip>.
        # Every reference counts, whatever the form of its id: Word also
        # writes ids such as "R5c1e9f0a2b3d4e6f", and an image referenced so
        # was deleted as unused
        imagedata_nodes <- xml_find_all(
          doc_part$get(),
          "/descendant::v:imagedata[@r:id]",
          ns = c(
            "v" = "urn:schemas-microsoft-com:vml",
            "r" = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
          )
        )
      })

      embed_list <- c(
        xml_attr(blip_nodes, "embed"),
        xml_attr(imagedata_nodes, "id")
      )
      embed_data <- filter(
        .data = doc_part$rel_df(),
        basename(.data$type) %in% "image",
        .data$id %in% embed_list
      )
      embed_data <- embed_data$target
      image_files[[length(image_files) + 1]] <- embed_data
    }

    image_files <- do.call(c, image_files)
    image_files <- unique(image_files)

    base_doc <- file.path(x$package_dir, "word")
    existing_img <- list.files(
      file.path(base_doc, "media"),
      pattern = "\\.(png|jpg|jpeg|eps|emf|svg)$",
      ignore.case = TRUE,
      recursive = TRUE,
      full.names = TRUE
    )

    existing_img <- gsub(paste0(base_doc, "/"), "", existing_img, fixed = TRUE)
    unlink(
      file.path(base_doc, setdiff(existing_img, image_files)),
      force = TRUE
    )

    # these iterations will remove removed images from relationships
    for (doc_part in all_docs) {
      rel <- doc_part$relationship()
      rel_data <- rel$get_data()
      rel_data <- rel_data[basename(rel_data$type) %in% "image", ]
      rel_data <- rel_data[!file.exists(file.path(base_doc, rel_data$target)), ]
      if (nrow(rel_data) > 0) {
        rel$remove(rel_data$target)
        doc_part$save()
      }
    }
  } else if (inherits(x, "rpptx")) {
    rel_files <- list.files(
      x$package_dir,
      pattern = "\\.xml.rels$",
      recursive = TRUE,
      full.names = TRUE
    )
    # Targets can be relative or absolute, and URL encoded: compare file names.
    # All relationship types count, an image is not always of type 'image'.
    used_img <- basename(unlist(lapply(rel_files, function(x) {
      xml_attr(xml_children(read_xml(x)), "Target")
    })))

    existing_img <- list.files(
      file.path(x$package_dir, "ppt", "media"),
      pattern = "\\.(png|jpg|jpeg|eps|emf|svg)$",
      ignore.case = TRUE,
      recursive = TRUE,
      full.names = TRUE
    )
    img_names <- basename(existing_img)
    is_used <- img_names %in%
      used_img |
      vapply(img_names, utils::URLencode, character(1)) %in% used_img
    unlink(existing_img[!is_used], force = TRUE)
  }
  x
}

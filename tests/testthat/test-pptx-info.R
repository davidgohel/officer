dev_png <- function(
  filename,
  width = 800,
  height = 700,
  units = "px",
  res = 150
) {
  gdtools::register_liberationsans()
  ragg::agg_png(
    filename = filename,
    width = width,
    height = height,
    units = units,
    res = res
  )
  par(family = "Liberation Sans")
}


test_that("layout summary", {
  x <- read_pptx()
  laysum <- layout_summary(x)
  expect_is(laysum, "data.frame")
  expect_true(all(c("layout", "master") %in% names(laysum)))
  expect_is(laysum$layout, "character")
  expect_is(laysum$master, "character")
})


test_that("layout summary - layout order (#596)", {
  file <- test_path("docs_dir", "test-layouts-ordering.pptx")
  x <- read_pptx(file)
  df <- layout_summary(x)
  order_exp <- c(
    "Title Slide",
    "Title and Content",
    "Section Header",
    "Two Content",
    "Comparison",
    "Title Only",
    "Blank",
    "layout_8",
    "layout_9",
    "layout_10",
    "layout_11"
  )
  expect_equal(df$layout, order_exp)
  df <- x$slideLayouts$get_metadata() # used inside layout_summary
  expect_true(all(get_file_index(df$filename) == 1:11))

  file <- test_path("docs_dir", "test-layouts-ordering-3-masters.pptx")
  x <- read_pptx(file)
  df <- layout_summary(x)
  la <- c(
    "Title Slide",
    "Title and Content",
    "Section Header",
    "Two Content",
    "Comparison",
    "Title Only",
    "Blank"
  )
  order_exp <- rep(la, 3)
  expect_equal(df$layout, order_exp)
  order_exp <- rep(paste0("Master_", 1:3), each = length(la))
  expect_equal(df$master, order_exp)
})


test_that("layout properties", {
  x <- read_pptx()
  x <- add_slide(x, "Title and Content", "Office Theme")
  x <- ph_with(x, "Hello world", location = ph_location_type(type = "body"))
  x <- ph_with(x, "my title", location = ph_location_type(type = "title"))

  laypr <- layout_properties(
    x,
    layout = "Title and Content",
    master = "Office Theme"
  )

  expect_is(laypr, "data.frame")
  expect_true(all(
    c(
      "master_name",
      "name",
      "type",
      "offx",
      "offy",
      "cx",
      "cy",
      "rotation"
    ) %in%
      names(laypr)
  ))
  expect_is(laypr$master_name, "character")
  expect_is(laypr$name, "character")
  expect_is(laypr$type, "character")
  expect_is(laypr$offx, "numeric")
  expect_is(laypr$offy, "numeric")
  expect_is(laypr$cx, "numeric")
  expect_is(laypr$cy, "numeric")
  expect_is(laypr$rotation, "numeric")
})


test_that("layout properties - all phs for multiple masters (#597)", {
  file <- test_path("docs_dir/test-three-identical-masters.pptx")
  x <- read_pptx(file)
  lap <- layout_properties(x)

  expect_true(all(table(lap$ph) == 3)) # 3 identical masters => each ph 3 times

  l_df <- split(lap, lap$master_name) # phs sorted by y coords
  is_y_sorted <- vapply(
    l_df,
    function(x) {
      all(diff(x$offy) >= 0)
    },
    logical(1)
  )
  expect_true(all(is_y_sorted))
})


# what plot_layout_properties() draws: the arguments of its calls to text(),
# title() and legend()
layout_plot_calls <- function(...) {
  calls <- list(text = list(), title = list(), legend = list())
  record <- function(fun) {
    function(...) {
      calls[[fun]][[length(calls[[fun]]) + 1L]] <<- list(...)
      invisible()
    }
  }
  local_mocked_bindings(
    text = record("text"),
    title = record("title"),
    legend = record("legend")
  )
  grDevices::pdf(NULL)
  on.exit(grDevices::dev.off())
  plot_layout_properties(...)

  by_color <- function(col) {
    Filter(function(x) identical(x$col, col), calls$text)
  }
  list(
    title = vapply(calls$title, function(x) x$main, character(1)),
    labels = by_color("red"),
    types = by_color("blue"),
    ids = by_color("darkgreen"),
    legend = calls$legend
  )
}

test_that("plot layout properties (part 1)", {
  x <- read_pptx()
  props <- layout_properties(x, "Title Slide", "Office Theme")

  drawn <- layout_plot_calls(x, layout = "Title Slide", master = "Office Theme")
  expect_equal(drawn$title, "Title Slide [Office Theme]")
  expect_equal(drawn$labels[[1]]$labels, props$ph_label)
  expect_equal(
    drawn$types[[1]]$labels,
    c("ctrTitle [1]", "subTitle [1]", "dt [1]", "ftr [1]", "sldNum [1]")
  )
  expect_equal(drawn$ids[[1]]$labels, props$id)
  expect_length(drawn$legend, 0L)

  # labels only
  drawn <- layout_plot_calls(
    x,
    layout = "Title Slide",
    master = "Office Theme",
    labels = TRUE,
    type = FALSE,
    id = FALSE,
    title = FALSE
  )
  expect_length(drawn$title, 0L)
  expect_equal(drawn$labels[[1]]$labels, props$ph_label)
  expect_length(drawn$types, 0L)
  expect_length(drawn$ids, 0L)

  # no label
  drawn <- layout_plot_calls(
    x,
    layout = "Title Slide",
    master = "Office Theme",
    labels = FALSE
  )
  expect_length(drawn$labels, 0L)
  expect_length(drawn$types, 1L)
  expect_length(drawn$ids, 1L)

  # legend
  drawn <- layout_plot_calls(
    x,
    layout = "Title Slide",
    master = "Office Theme",
    legend = TRUE
  )
  expect_length(drawn$legend, 1L)
  expect_equal(
    drawn$legend[[1]]$legend,
    c("type [type_idx]", "ph_label", "id")
  )

  # issue #604: each text is drawn on its own placeholder
  x <- read_pptx(test_path("docs_dir/test-content-order.pptx"))
  props <- layout_properties(x, "Many Contents", "Office Theme")
  drawn <- layout_plot_calls(
    x,
    layout = "Many Contents",
    master = "Office Theme"
  )
  expect_equal(drawn$labels[[1]]$labels, props$ph_label)
  expect_equal(drawn$labels[[1]]$x, props$offx + props$cx / 2)
  expect_equal(drawn$labels[[1]]$y, -(props$offy + props$cy / 2))
  expect_equal(
    drawn$types[[1]]$labels,
    paste0(props$type, " [", props$type_idx, "]")
  )
  expect_equal(drawn$types[[1]]$x, props$offx)
  expect_equal(drawn$ids[[1]]$labels, props$id)
  expect_equal(drawn$ids[[1]]$x, props$offx + props$cx)
})


test_that("plot layout properties (part 2)", {
  opts <- options(cli.num_colors = 1) # suppress colors for error message check
  on.exit(options(opts))

  # issue #645: cex arg flexibility
  x <- read_pptx()
  expect_no_error(plot_layout_properties(x, "Title and Content", cex = 0))
  expect_no_error(plot_layout_properties(x, "Title and Content", cex = 1:3))
  expect_no_error(plot_layout_properties(
    x,
    "Title and Content",
    cex = as.list(1:3)
  ))
  expect_no_error(plot_layout_properties(
    x,
    "Title and Content",
    cex = list(t = 1, i = 2)
  ))
  expect_no_error(plot_layout_properties(
    x,
    "Title and Content",
    cex = c(t = 1, i = 2)
  ))

  # issue #645: plot default layout if there are no slides yet, else  show current slide's layout
  x <- read_pptx()
  expect_error(
    plot_layout_properties(x),
    "No `layout` selected and no slides in presentation",
    fixed = TRUE
  )
  x <- layout_default(x, "Two Content")
  expect_message(
    plot_layout_properties(x),
    'Showing default layout: "Two Content"',
    fixed = TRUE
  )
  x <- add_slide(x, "Title and Content")
  expect_message(
    plot_layout_properties(x),
    "Showing current slide's layout: \"Title and Content\"",
    fixed = TRUE
  )
  # issue 666: specify which slide's layout to plot by index
  expect_message(
    plot_layout_properties(x, slide_idx = 1),
    "Showing layout of slide 1: \"Title and Content\"",
    fixed = TRUE
  )
  expect_no_error(plot_layout_properties(x, "Title and Content", legend = TRUE))
})


par(family = "")

test_that("slide summary", {
  x <- read_pptx()
  x <- add_slide(x, "Title and Content", "Office Theme")
  x <- ph_with(x, "Hello world", location = ph_location_type(type = "body"))
  x <- ph_with(x, "my title", location = ph_location_type(type = "title"))

  sm <- slide_summary(x)

  expect_is(sm, "data.frame")
  expect_equal(nrow(sm), 2)
  expect_true(all(c("id", "type", "offx", "offy", "cx", "cy") %in% names(sm)))
  expect_is(sm$id, "character")
  expect_is(sm$type, "character")
  expect_true(is.double(sm$offx))
  expect_true(is.double(sm$offy))
  expect_true(is.double(sm$cx))
  expect_true(is.double(sm$cy))
})


test_that("plot layout properties: layout arg takes numeric index", {
  x <- read_pptx()
  las <- layout_summary(x)
  ii <- as.numeric(rownames(las))

  discarded_plot <- function(x, layout = NULL, master = NULL) {
    # avoid Rplots.pdf creation
    file <- tempfile(fileext = ".png")
    dev_png(file, width = 7, height = 6, res = 150, units = "in")
    plot_layout_properties(x, layout, master)
    dev.off()
  }

  for (idx in ii) {
    expect_no_error(discarded_plot(x, idx))
  }
  expect_no_error(discarded_plot(x, 1, "Office Theme"))
})


test_that("color scheme", {
  x <- read_pptx()
  cs <- color_scheme(x)

  expect_is(cs, "data.frame")
  expect_equal(ncol(cs), 4)
  expect_true(all(c("name", "type", "value", "theme") %in% names(cs)))
  expect_is(cs$name, "character")
  expect_is(cs$type, "character")
  expect_is(cs$value, "character")
  expect_is(cs$theme, "character")
})

remove_master_shapes <- function(file, master = "slideMaster1.xml") {
  dir <- tempfile()
  unpack_folder(file, dir)
  master_file <- file.path(dir, "ppt/slideMasters", master)
  doc <- read_xml(master_file)
  shapes <- xml_find_all(
    doc,
    "p:cSld/p:spTree/*[not(self::p:nvGrpSpPr or self::p:grpSpPr)]"
  )
  xml_remove(shapes)
  write_xml(doc, master_file)
  pack_folder(dir, tempfile(fileext = ".pptx"))
}

test_that("layout_properties() returns the name of a master without shapes", {
  x <- read_pptx(remove_master_shapes(
    system.file("template", "template.pptx", package = "officer")
  ))
  expect_gt(nrow(layout_properties(x)), 0)
  expect_equal(unique(layout_properties(x)$master_name), "Office Theme")
})

test_that("layout_properties() keeps each master apart when one has no shapes", {
  file <- "docs_dir/test-three-identical-masters.pptx"
  x <- read_pptx(remove_master_shapes(file))
  props <- layout_properties(x)
  expect_false(anyNA(props$master_name))
  expect_setequal(props$master_name, paste0("Master_", 1:3))

  # the other masters are not affected
  ref <- layout_properties(read_pptx(file))
  for (master in c("Master_2", "Master_3")) {
    new_rows <- props[props$master_name == master, ]
    ref_rows <- ref[ref$master_name == master, ]
    rownames(new_rows) <- NULL
    rownames(ref_rows) <- NULL
    expect_equal(new_rows, ref_rows)
  }
})

test_that("read_pptx() explains that a file has no layout", {
  expect_error(
    read_pptx("docs_dir/test-no-layouts.pptx"),
    "No slide layout found"
  )
})

test_that("to_rtf works with default strings and ftext", {
  expect_equal(to_rtf(NULL), "")

  str <- "Default string"
  expect_equal(to_rtf(str), str)

  properties2 <- fp_text(bold = TRUE, shading.color = "yellow")
  ft <- ftext("Some text", properties2)
  expect_equal(
    to_rtf(ft),
    "{%font:Arial%\\b\\fs20%ftcolor:black% {%ftshading:yellow%Some text}}"
  )
})

test_that("rtf run properties do not apply to the next runs", {
  # each run with properties is a group: '\b' of the first run must not
  # make the second one bold
  p <- fpar(
    ftext("bold", fp_text(bold = TRUE)),
    ftext(" plain", fp_text_lite()),
    run_word_field("PAGE", prop = fp_text(italic = TRUE)),
    ftext(" after")
  )
  out <- to_rtf(p)
  expect_match(out, "{%font:Arial%\\b\\fs20", fixed = TRUE)
  expect_match(out, "bold} plain{", fixed = TRUE)
  expect_match(out, "{%font:Arial%\\i\\fs20", fixed = TRUE)
  expect_match(out, "{\\fldrslt }}} after\\par}", fixed = TRUE)
  # groups are balanced
  chars <- strsplit(gsub("\\\\[{}]", "", out), "")[[1]]
  expect_equal(sum(chars == "{"), sum(chars == "}"))
})

test_that("to_rtf works with fpar and external images", {
  img.file <- file.path(R.home("doc"), "html", "logo.jpg")

  bold_face <- shortcuts$fp_bold(font.size = 12)
  bold_redface <- update(bold_face, color = "red")
  fpar_1 <- fpar(
    "Hello World, ",
    ftext("how ", prop = bold_redface),
    external_img(src = img.file, height = 1.06 / 2, width = 1.39 / 2),
    ftext(" you?", prop = bold_face)
  )
  expect_true(grepl("Hello World, ", to_rtf(fpar_1)))
})

test_that("to_rtf works with run_word_field, run_pagebreak, run_columnbreak, and run_linebreak", {
  out <- to_rtf(run_word_field(field = "PAGE  \\* MERGEFORMAT"))

  expect_true(grepl("PAGE", out))

  fp_t <- fp_text(font.size = 12, bold = TRUE)
  an_fpar <- fpar(
    "let's add a break page",
    run_pagebreak(),
    ftext("and blah blah!", fp_t)
  )

  expect_true(grepl(" let's add a break page", to_rtf(an_fpar)))
  expect_true(grepl("and blah blah", to_rtf(an_fpar)))

  expect_true(grepl("column", to_rtf(run_columnbreak())))

  fp_t <- fp_text(font.size = 12, bold = TRUE)
  an_fpar <- fpar(
    "let's add a line break",
    run_linebreak(),
    ftext("and blah blah!", fp_t)
  )

  expect_true(grepl(" let's add a line break", to_rtf(an_fpar)))
  expect_true(grepl("and blah blah", to_rtf(an_fpar)))
})

test_that("to_rtf works with hyperlinks and block_list", {
  ft <- fp_text(font.size = 12, bold = TRUE)
  ft <- hyperlink_ftext(
    href = "https://cran.r-project.org/index.html",
    text = "some text",
    prop = ft
  )

  expect_true(grepl("HYPERLINK", to_rtf(ft)))

  fpt_blue_bold <- fp_text(color = "#006699", bold = TRUE)
  fpt_red_italic <- fp_text(color = "#C32900", italic = TRUE)

  value <- block_list(
    fpar(ftext("hello world\\t", fpt_blue_bold)),
    fpar(
      ftext("hello", fpt_blue_bold),
      " ",
      ftext("world", fpt_red_italic)
    ),
    fpar(
      ftext("hello world", fpt_red_italic)
    )
  )

  expect_true(grepl("C32900", to_rtf(value)))
  expect_true(grepl("006699", to_rtf(value)))
  expect_true(grepl("hello world", to_rtf(value)))
})

test_that("to_rtf works for run_autonum", {
  ra <- run_autonum(
    seq_id = "tab",
    pre_label = "Table ",
    bkm = "anytable",
    tnd = 2,
    tns = " "
  )

  expect_true(grepl("bkmkstart anytable", to_rtf(ra)))
  expect_true(grepl("SEQ tab", to_rtf(ra)))

  rr <- run_reference("a_ref")

  expect_true(grepl("REF a_ref ", to_rtf(rr)))

  ps <- prop_section(
    page_size = page_size(orient = "landscape"),
    page_margins = page_mar(top = 2),
    type = "continuous"
  )
  bs <- block_section(ps)

  expect_true(grepl("lndscpsxn", to_rtf(bs)))
  expect_true(grepl("pghsxn11906", to_rtf(bs)))
  expect_true(grepl("margt2880", to_rtf(bs))) # top = 2

  expect_true(grepl("margb1417", to_rtf(page_mar())))
  expect_true(grepl("colw3600", to_rtf(section_columns())))
  expect_true(grepl("pgwsxn16838", to_rtf(page_size(orient = "landscape"))))
  expect_true(grepl("lndscpsxn", to_rtf(page_size(orient = "landscape"))))
})

test_that("tcpr_rtf is retrieved by format", {
  obj <- fp_cell(margin = 1)
  fp_c <- update(obj, margin.bottom = 5)

  expect_true(grepl("clvertalc", format(fp_c, "rtf")))
})

test_that("to_rtf with fp_par_lite", {
  x <- fpar("hello", fp_p = fp_par_lite())
  expect_equal(to_rtf(x), "{hello\\par}")
  x <- fpar("hello", fp_p = fp_par_lite(text.align = "center"))
  expect_equal(to_rtf(x), "{\\pard\\qc hello\\par}")
})

test_that("border_rtf", {
  x <- fp_border()
  expect_equal(
    border_rtf(x, side = "right"),
    "\\clbrdrr\\brdrs\\brdrw20%ftlinecolor:black%"
  )
  expect_equal(
    border_rtf(x, side = "left"),
    "\\clbrdrl\\brdrs\\brdrw20%ftlinecolor:black%"
  )
  expect_equal(
    border_rtf(x, side = "top"),
    "\\clbrdrt\\brdrs\\brdrw20%ftlinecolor:black%"
  )
  expect_equal(
    border_rtf(x, side = "bottom"),
    "\\clbrdrb\\brdrs\\brdrw20%ftlinecolor:black%"
  )
})

test_that("fp_text_lite and rtf", {
  x <- fp_text_lite()
  expect_equal(format(x, type = "rtf"), "")
  x <- fp_text_lite(vertical.align = "superscript", font.size = 12)
  expect_equal(format(x, type = "rtf"), "\\super\\up6\\fs24 ")
  x <- fp_text_lite(vertical.align = "subscript", font.size = 12)
  expect_equal(format(x, type = "rtf"), "\\sub\\dn6\\fs24 ")
})

test_that("to_rtf.section_columns emits per-column widths (#726)", {
  x <- section_columns(widths = c(2, 3), space = 0.25)
  out <- officer:::to_rtf.section_columns(x)
  expect_equal(
    out,
    "\\cols2\\colsx360\\colno1\\colw2880\\colsr360\\colno2\\colw4320"
  )

  # sep = TRUE adds \linebetcol just after the global \colsx
  x2 <- section_columns(widths = c(2, 3), space = 0.25, sep = TRUE)
  expect_equal(
    officer:::to_rtf.section_columns(x2),
    "\\cols2\\colsx360\\linebetcol\\colno1\\colw2880\\colsr360\\colno2\\colw4320"
  )

  # three columns: two \colsr entries (one per non-last column)
  x3 <- section_columns(widths = c(1, 2, 3), space = 0.5)
  out3 <- officer:::to_rtf.section_columns(x3)
  expect_match(out3, "\\\\colno1\\\\colw1440\\\\colsr720")
  expect_match(out3, "\\\\colno2\\\\colw2880\\\\colsr720")
  expect_match(out3, "\\\\colno3\\\\colw4320(?!\\\\colsr)", perl = TRUE)
})

test_that("block_section emits \\sect before section properties (#726)", {
  bs <- block_section(prop_section(
    section_columns = section_columns(widths = c(2, 3), space = 0.25)
  ))
  out <- to_rtf(bs)
  # block_section() configures the section that follows: \sect closes
  # the previous section, then the property keywords apply to the new
  # one.
  expect_match(out, "^\\\\sect\\\\sectd")
  expect_match(out, "\\\\sectd.*\\\\cols2\\\\colsx360")
})

test_that("run_columnbreak emits a delimiter after \\column (#726)", {
  # The trailing space prevents "\columnRight" from being parsed as a
  # single unknown control word when text follows directly.
  expect_equal(to_rtf(run_columnbreak()), "\\column ")
})

test_that("each block_section emits its own {\\header}{\\footer} with resolved colors", {
  hf <- function(label, color) {
    block_list(fpar(ftext(label, fp_text_lite(color = color))))
  }
  default_section <- prop_section(
    header_default = hf("DEFAULT-H", "#006699"),
    footer_default = hf("DEFAULT-F", "#666666")
  )
  sec_b <- block_section(prop_section(
    type = "nextPage",
    header_default = hf("SECB-H", "#aa0000"),
    footer_default = hf("SECB-F", "#00aa00")
  ))

  doc <- rtf_doc(def_sec = default_section)
  doc <- rtf_add(doc, fpar(ftext("body of default section")))
  doc <- rtf_add(doc, sec_b)
  doc <- rtf_add(doc, fpar(ftext("body of section B")))

  target <- tempfile(fileext = ".rtf")
  print(doc, target = target)
  rtf <- paste(readLines(target, warn = FALSE), collapse = "\n")

  # both sections have header and footer groups
  expect_equal(length(gregexpr("\\{\\\\header", rtf)[[1]]), 2L)
  expect_equal(length(gregexpr("\\{\\\\footer", rtf)[[1]]), 2L)
  expect_match(rtf, "DEFAULT-H")
  expect_match(rtf, "SECB-H")
  expect_match(rtf, "SECB-F")
  # colors used only in headers/footers are registered and resolved (no raw placeholders)
  expect_false(grepl("%ftcolor:", rtf, fixed = TRUE))
  # default section header sits before the \sect that closes that section
  default_h_pos <- regexpr("DEFAULT-H", rtf)
  secb_props_pos <- regexpr("\\\\sect\\\\sectd", rtf)
  expect_true(default_h_pos < secb_props_pos)
})

test_that("jpeg images are written as jpeg, other formats as png", {
  # a JPEG was declared PNG with JPEG data, then converted to PNG: RTF holds
  # JPEG as it is (\\jpegblip), a smaller file without a conversion
  img <- file.path(R.home("doc"), "html", "logo.jpg")
  blip <- function(rtf) {
    sub(
      "^.*\\\\(png|jpeg)blip\\\\picwgoal[0-9]+\\\\pichgoal[0-9]+ ([0-9a-f]{6}).*$",
      "\\1 \\2",
      rtf
    )
  }
  inline <- to_rtf(external_img(img, width = 1, height = 1))
  expect_equal(blip(inline), "jpeg ffd8ff")
  floating <- to_rtf(floating_external_img(img, width = 1, height = 1))
  expect_equal(blip(floating), "jpeg ffd8ff")

  skip_if_not_installed("magick")
  gif <- tempfile(fileext = ".gif")
  magick::image_write(magick::image_read(img), path = gif, format = "gif")
  expect_equal(
    blip(to_rtf(external_img(gif, width = 1, height = 1))),
    "png 89504e"
  )
})

test_that("rtf paragraph spacing: space before is padding.top", {
  fp <- fp_par(padding.top = 10, padding.bottom = 2)
  expect_match(format(fp, type = "rtf"), "\\sb200\\sa40", fixed = TRUE)
  # the same in Word
  wml <- format(fp, type = "wml")
  expect_match(wml, "w:after=\"40\" w:before=\"200\"", fixed = TRUE)
})

test_that("rtf bookmarks and their references share a name Word reads", {
  # Word ignores a bookmark of an RTF document whose name holds another
  # character than a letter, a digit or '_', and reads only 40 characters
  name_of <- function(id) {
    bkm <- to_rtf(run_autonum(seq_id = "tab", bkm = id))
    ref <- to_rtf(run_reference(id))
    name_bkm <- sub(".*\\\\bkmkstart ([^}]*)\\}.*", "\\1", bkm)
    name_ref <- sub(".*REF ([^ ]*) .*", "\\1", ref)
    expect_identical(name_ref, name_bkm)
    name_bkm
  }
  ids <- c(
    "tab:ventes",
    "tab_ventes",
    "tbl-ventes",
    "tbl-ventes-par-region-et-trimestre",
    "tbl-ventes-par-region-et-trimestre-2025"
  )
  names <- vapply(ids, name_of, character(1))
  expect_true(all(grepl("^[0-9A-Za-z_]{1,40}$", names)))
  expect_false(anyDuplicated(names) > 0)
  expect_match(names[["tab:ventes"]], "^tab_ventes_[0-9a-f]{8}$")
  # names Word reads are kept
  expect_identical(names[["tab_ventes"]], "tab_ventes")
})

test_that("rtf text shading ends its control word and skips transparent", {
  # without a space after \\cbN, the text that follows is read as part of
  # the control word: a leading space is lost, a digit changes the index; a
  # transparent shading writes no shading at all
  p <- fpar(
    ftext("A", fp_text(shading.color = "yellow")),
    ftext("5 kg", fp_text(shading.color = "yellow")),
    ftext(" after", fp_text(shading.color = "transparent"))
  )
  path <- withr::local_tempfile(fileext = ".rtf")
  print(rtf_add(rtf_doc(), p), target = path)
  rtf <- paste(readLines(path, warn = FALSE), collapse = "")
  expect_match(rtf, "\\\\chshdng0\\\\chcbpat([0-9]+)\\\\cb\\1 5 kg}")
  expect_match(rtf, "\\\\cf[0-9]+  after}")
  expect_no_match(rtf, "%ftshading", fixed = TRUE)
  expect_no_match(rtf, "highlight", fixed = TRUE)
  expect_false(grepl("chcbpat[0-9]+\\\\cb[0-9]+ after", rtf))
})

test_that("rtf field switches of run_autonum are escaped", {
  # a single backslash in \fldinst is an RTF control word that readers
  # drop: '\r 5' was lost, and Word read '5' as a bookmark name
  out <- to_rtf(run_autonum(seq_id = "fig", start_at = 5, tnd = 1, tns = "-"))
  expect_match(out, "SEQ fig \\\\* Arabic \\\\r 5}", fixed = TRUE)
  expect_match(out, "STYLEREF 1 \\\\r}", fixed = TRUE)
})

test_that("rtf section with a first page writes the default header for all pages", {
  # without \facingp, Word ignores \headerl: the pages after the first one
  # had no header nor footer
  sec <- prop_section(
    header_default = block_list(fpar("H-DEFAULT")),
    header_first = block_list(fpar("H-FIRST")),
    footer_default = block_list(fpar("F-DEFAULT")),
    footer_first = block_list(fpar("F-FIRST"))
  )
  path <- withr::local_tempfile(fileext = ".rtf")
  print(rtf_add(rtf_doc(def_sec = sec), fpar("body")), target = path)
  out <- paste(readLines(path, warn = FALSE), collapse = "")
  expect_match(out, "\\titlepg", fixed = TRUE)
  expect_match(out, "{\\header {", fixed = TRUE)
  expect_match(out, "{\\footer {", fixed = TRUE)
  expect_no_match(out, "\\headerl", fixed = TRUE)
  expect_no_match(out, "\\footerl", fixed = TRUE)
})

test_that("rtf default header goes to the odd pages, even header to the even", {
  # the default pages of Word are the odd ones, the right pages of RTF:
  # the two were inverted
  sec <- prop_section(
    header_default = block_list(fpar("H-DEFAULT")),
    header_even = block_list(fpar("H-EVEN")),
    footer_default = block_list(fpar("F-DEFAULT")),
    footer_even = block_list(fpar("F-EVEN"))
  )
  path <- withr::local_tempfile(fileext = ".rtf")
  print(rtf_add(rtf_doc(def_sec = sec), fpar("body")), target = path)
  out <- paste(readLines(path, warn = FALSE), collapse = "")
  expect_match(out, "\\facingp", fixed = TRUE)
  expect_match(out, "\\{\\\\headerr [^}]*H-DEFAULT")
  expect_match(out, "\\{\\\\headerl [^}]*H-EVEN")
  expect_match(out, "\\{\\\\footerr [^}]*F-DEFAULT")
  expect_match(out, "\\{\\\\footerl [^}]*F-EVEN")
})

test_that("rtf breaks end their control word before a digit", {
  # '\line12' is read as '\line' with the parameter 12: the digits were
  # lost from the text
  out <- to_rtf(fpar(
    "A",
    run_linebreak(),
    "12 rue",
    run_pagebreak(),
    "2026",
    run_columnbreak(),
    "3"
  ))
  expect_match(out, "\\line 12 rue", fixed = TRUE)
  expect_match(out, "\\page 2026", fixed = TRUE)
  expect_false(grepl("\\\\(line|page|column|tab)[0-9]", out))
})

test_that("a section added before any content defines the first section", {
  # it closed an empty first section: a blank page in Word
  rtf_text <- function(doc) {
    path <- print(doc, target = tempfile(fileext = ".rtf"))
    paste(readLines(path, warn = FALSE), collapse = "")
  }
  land <- block_section(prop_section(
    page_size = page_size(orient = "landscape")
  ))
  port <- block_section(prop_section(
    page_size = page_size(orient = "portrait")
  ))
  count <- function(txt, x) {
    lengths(regmatches(txt, gregexpr(x, txt, fixed = TRUE)))
  }

  one <- rtf_text(rtf_add(rtf_add(rtf_doc(), land), fpar("a")))
  expect_equal(count(one, "\\sect\\sectd"), 0)
  expect_match(one, "\\lndscpsxn", fixed = TRUE)

  two <- rtf_text(rtf_add(
    rtf_add(rtf_add(rtf_add(rtf_doc(), land), fpar("a")), port),
    fpar("b")
  ))
  expect_equal(count(two, "\\sect\\sectd"), 1)

  # content first: the section still opens a second section
  after <- rtf_text(rtf_add(
    rtf_add(rtf_add(rtf_doc(), fpar("a")), land),
    fpar("b")
  ))
  expect_equal(count(after, "\\sect\\sectd"), 1)
})

test_that("a picture to convert for RTF needs package magick", {
  gif <- tempfile(fileext = ".gif")
  file.create(gif)
  png <- tempfile(fileext = ".png")
  writeBin(as.raw(1:3), png)

  # rlang::check_installed() replaced has_magick() here, so the absence of the
  # package is simulated on it rather than on a predicate of ours. The point of
  # the test is unchanged: the message names the file that needs converting.
  local_mocked_bindings(
    check_installed = function(pkg, reason = NULL, ...) {
      cli::cli_abort("The package {.pkg {pkg}} is required {reason}")
    },
    .package = "rlang"
  )
  expect_error(rtf_image_blip(gif), "magick")
  expect_error(rtf_image_blip(gif), "\\.gif")
  # a PNG is written as is, magick is not needed
  expect_equal(rtf_image_blip(png)$hex, "010203")
})

test_that("fp_par(shading.color) shades the paragraph", {
  # It was read nowhere: ppr_rtf() never looked at shading.color, so the value
  # was accepted and dropped without a word. Checked in Word, not only in the
  # bytes: the PDF it produces holds one full-width rectangle per line of the
  # paragraph, in the asked colour.
  ppr <- function(...) officer:::ppr_rtf(fp_par(...))

  expect_match(ppr(shading.color = "orange"), "%ftparbg:orange%", fixed = TRUE)
  expect_match(
    ppr(shading.color = "#ADD8E6"),
    "%ftparbg:#ADD8E6%",
    fixed = TRUE
  )

  # transparent and NA leave the paragraph alone.
  expect_false(grepl("ftparbg", ppr(shading.color = "transparent")))
  expect_false(grepl("ftparbg", ppr()))

  # The marker becomes \cbpatN in the written file, numbered from the colour
  # table, and nothing is left unresolved.
  f <- tempfile(fileext = ".rtf")
  d <- rtf_doc(normal_par = fp_par(), normal_chunk = fp_text_lite())
  d <- rtf_add(d, fpar(ftext("plain")))
  d <- rtf_add(
    d,
    fpar(
      ftext("shaded"),
      fp_p = fp_par(shading.color = "orange")
    )
  )
  print(d, target = f)
  txt <- paste(readLines(f, warn = FALSE), collapse = "\n")

  expect_match(txt, "\\\\cbpat[0-9]+")
  expect_false(grepl("%ftparbg", txt, fixed = TRUE))
  # The colour reached the table: orange is 255, 165, 0.
  expect_match(txt, "red255\\\\green165\\\\blue0")

  # A cell's background keeps its own control word, \clcbpat, which is not the
  # same as a paragraph's.
  expect_match(
    officer:::tcpr_rtf(fp_cell(background.color = "orange")),
    "%ftbgcolor:orange%",
    fixed = TRUE
  )
})

test_that("a highlighted run does not eat the next run's leading space", {
  # RTF consumes the space that follows a control word as its delimiter, so
  # \highlight0 used to take the next run's own leading space with it and Word
  # rendered two words joined -- measured as "jaunea l'interieur". The
  # background is now a group of its own, whose closing brace delimits.
  jaune <- fp_text_lite(shading.color = "yellow")

  expect_match(to_rtf(ftext("mot", jaune)), "\\}$")
  p <- fpar(ftext("mot", jaune), ftext(" apres"))
  expect_match(to_rtf(p), "mot} apres", fixed = TRUE)

  # Two highlighted runs in a row keep both spaces.
  p2 <- fpar(
    ftext("un", jaune),
    ftext(" et "),
    ftext("deux", jaune),
    ftext(" fin")
  )
  rtf <- to_rtf(p2)
  expect_match(rtf, "un} et ", fixed = TRUE)
  expect_match(rtf, "deux} fin", fixed = TRUE)

  # Nothing is added where the caller did not ask for a space.
  p3 <- fpar(ftext("mot", jaune), ftext("colle"))
  expect_match(to_rtf(p3), "mot}colle", fixed = TRUE)

  # A run that carries another property keeps its own group around it.
  p4 <- fpar(
    ftext("mot", fp_text_lite(shading.color = "yellow", bold = TRUE)),
    ftext(" apres")
  )
  expect_match(to_rtf(p4), "mot}} apres", fixed = TRUE)
})

test_that("the text flow of a cell is a cell property", {
  # \stextflow is a section property, which Word ignores in a cell
  rtf <- paste(
    officer:::tcpr_rtf(fp_cell(text.direction = "btlr")),
    officer:::tcpr_rtf(fp_cell(text.direction = "tbrl"))
  )
  expect_match(rtf, "\\cltxbtlr", fixed = TRUE)
  expect_match(rtf, "\\cltxtbrl", fixed = TRUE)
  expect_no_match(rtf, "stextflow", fixed = TRUE)
})

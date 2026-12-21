# What a refused argument says.
#
# These used to be `stopifnot()` calls, so the message was the source of the
# condition that failed: `inherits(blocks, "block_list") is not TRUE` names an
# internal predicate and says neither what was given nor what was wanted. The
# helpers of R/utils.R say the argument, the class or type expected and the one
# received.
#
# The part that is easiest to lose on a later edit is the last expectation of
# each block: the error must blame the function the user called. The helpers
# take `call = parent.frame()` for that, and a helper calling another has to
# pass its own along, or the blame stops at the helper.

test_that("a wrong class names the argument, both classes and the function", {
  doc <- read_docx()

  expect_error(body_add_blocks(doc, 3), "Incorrect input for `blocks`")
  expect_error(
    body_add_blocks(doc, 3),
    "Expected <block_list> but got <numeric>"
  )

  err <- expect_error(body_add_blocks(doc, 3))
  expect_match(deparse(err$call)[1], "body_add_blocks", fixed = TRUE)
})

test_that("the class received is the one shown, not a guess", {
  # A document of the wrong kind is the common mistake, and the message is only
  # useful if it says which kind came in.
  expect_error(docx_comments(read_pptx()), "Expected <rdocx> but got <rpptx>")
  expect_error(sheet_names(read_docx()), "Expected <rxlsx> but got <rdocx>")
  expect_error(rtf_styles_info(list()), "Expected <rtf> but got <list>")
})

test_that("a string check tells a wrong type from a wrong length", {
  doc <- read_docx()

  # not a character vector at all
  expect_error(
    body_replace_text_at_bkm(doc, 1, "v"),
    "Expected a single string but got a number"
  )
  # a character vector of the wrong length: the count is what the caller needs
  expect_error(
    image_dims(c("a", "b")),
    "Expected a single string but got 2 of them"
  )
})

test_that("a logical check says TRUE or FALSE", {
  doc <- read_docx()
  expect_error(
    body_replace_all_text(doc, "a", "b", only_at_cursor = "oui"),
    "Expected `TRUE` or `FALSE` but got a string"
  )
})

test_that("a wrong choice lists the choices and shows the value", {
  # The three format() methods took `type %in% c(...)` through stopifnot, which
  # printed the vector as code. The list is readable now, and `type` is shown.
  for (object in list(fp_text(), fp_par(), fp_cell())) {
    expect_error(
      format(object, type = "docx"),
      'is one of "wml", "pml", "html", or "rtf", not "docx"',
      fixed = TRUE
    )
  }
})

test_that("run_autonum names the argument at fault, one at a time", {
  # Seven conditions used to share one stopifnot, so whichever failed first was
  # reported as its own source code.
  expect_error(run_autonum(tnd = -1), "`tnd` counts headings")
  expect_error(run_autonum(tns = c("a", "b")), "Incorrect input for `tns`")
  expect_error(run_autonum(start_at = "x"), "Incorrect input for `start_at`")
  expect_error(run_autonum(prop = "gras"), "Expected <fp_text> or `NULL`")
  # and the way out is named for the one argument that takes an object
  expect_error(run_autonum(prop = "gras"), "fp_text_lite")
})

test_that("check_unit lists the units and does not print a stray quote", {
  # The message read '`unit` was parsec".' -- an escaped quote left in the
  # template.
  err <- expect_error(
    body_add_img(read_docx(), "x.png", width = 1, height = 1, unit = "parsec")
  )
  msg <- cli::ansi_strip(conditionMessage(err))
  expect_match(msg, 'should be one of "in", "cm", or "mm"', fixed = TRUE)
  expect_match(msg, '`unit` was "parsec"', fixed = TRUE)
  # the defect was the missing opening quote, not the closing one: the template
  # held `{.emph {unit}\"}`, so the value came out as `parsec"` unopened
  expect_false(grepl('was parsec', msg, fixed = TRUE))
  expect_match(deparse(err$call)[1], "body_add_img", fixed = TRUE)
})

test_that("stop_if_not_in_slide_range still blames the exported function", {
  # It already took `call`; the helpers it calls did not, so a bad `x` or a bad
  # index type was blamed on stop_if_not_in_slide_range() itself.
  err <- expect_error(remove_slide(read_pptx(), index = 99L))
  expect_match(deparse(err$call)[1], "remove_slide", fixed = TRUE)
})

test_that("a missing package is reported once, not three times", {
  # `requireNamespace()` without `quietly = TRUE` writes two lines of its own
  # before the stop() that follows it:
  #
  #   Loading required namespace: rsvg
  #   Failed with error:  'there is no package called 'rsvg''
  #   Error : package 'rsvg' is required to convert svg file to rasters.
  #
  # rlang::check_installed() says it once, with a class of its own, and offers
  # to install the package in an interactive session. This test guards the
  # convention rather than one call site, because the noise comes back the
  # moment a bare requireNamespace() is added.
  skip_if_not(dir.exists(test_path("../../R")), "sources not available")

  sources <- list.files(
    test_path("../../R"),
    pattern = "[.]R$",
    full.names = TRUE
  )
  lines <- unlist(lapply(sources, readLines, warn = FALSE))
  lines <- lines[!grepl("^\\s*#", lines)]
  loud <- grep("requireNamespace\\(", lines, value = TRUE)
  loud <- loud[!grepl("quietly\\s*=\\s*TRUE", loud)]

  expect_equal(loud, character(0))
})

test_that("check_installed carries the version and the reason", {
  # equatags is needed at 0.4.0 or above, and rmarkdown at 1.10.14: the bound
  # used to be compared by hand with compareVersion().
  err <- expect_error(
    rlang::check_installed(
      "anImpossiblePackageName",
      version = "0.4.0",
      reason = "to write equations."
    )
  )
  expect_s3_class(err, "rlib_error_package_not_found")
  msg <- cli::ansi_strip(conditionMessage(err))
  expect_match(msg, "(>= 0.4.0)", fixed = TRUE)
  expect_match(msg, "to write equations", fixed = TRUE)
})


# A message written twice is a check that is missing.
#
# Each block below covers one text that used to appear at two or more sites.
# What matters in them is not the wording but the part the duplicate had no
# room for: the value refused, what there is instead, or the function that
# resolves it. Those are the assertions to keep if the wording changes.

test_that("a missing bookmark lists the bookmarks there are", {
  x <- read_docx()
  x <- body_add_par(x, "a")
  x <- body_bookmark(x, "intro")
  x <- body_add_par(x, "b")
  x <- body_bookmark(x, "methode")

  err <- expect_error(cursor_bookmark(x, "resume"), class = "rlang_error")
  msg <- cli::ansi_strip(conditionMessage(err))
  expect_match(msg, "resume")
  expect_match(msg, "intro")
  expect_match(msg, "methode")
  expect_match(msg, "docx_bookmarks")
  expect_match(deparse(err$call)[1], "cursor_bookmark")
})

test_that("a document with no bookmark says so rather than listing nothing", {
  expect_error(cursor_bookmark(read_docx(), "resume"), "holds no bookmark")
})

test_that("an empty presentation names the function that fills it", {
  x <- read_pptx()
  for (f in list(slide_summary, remove_slide, function(x) on_slide(x, 1))) {
    err <- expect_error(f(x), class = "rlang_error")
    expect_match(cli::ansi_strip(conditionMessage(err)), "add_slide")
  }
})

test_that("read_docx and read_pptx say which extension they wanted", {
  expect_error(read_docx("absent.pptx"), "\"docx\" file is expected")
  expect_error(read_pptx("absent.docx"), "\"pptx\" file is expected")
})

test_that("a style_id names the character it refuses", {
  x <- read_docx()
  err <- expect_error(
    docx_set_paragraph_style(x, "mon style", "Mon style", fp_p = fp_par()),
    class = "rlang_error"
  )
  msg <- cli::ansi_strip(conditionMessage(err))
  expect_match(msg, "mon style")
  # The old message said "ascii characters", which a space also is.
  expect_match(msg, "letters, digits")
})

test_that("additional_ns tells the wrong type from the missing names", {
  x <- read_docx()
  expect_error(body_append_start_context(x, 1:2), "integer vector")
  expect_error(body_append_start_context(x, c("http://x")), "no names")
})

test_that("a refused colour shows the value and a way to write one", {
  err <- expect_error(
    to_pml(block_table(head(iris, 2)), bg = "bleu ciel"),
    class = "rlang_error"
  )
  msg <- cli::ansi_strip(conditionMessage(err))
  expect_match(msg, "bleu ciel")
  expect_match(msg, "#RRGGBB")
})

test_that("each cause of an invalid cell reference has its own message", {
  expect_error(officer:::parse_cell_ref("3A"), "letters then digits")
  expect_error(officer:::parse_cell_ref("A0"), "Rows are numbered from 1")
})


# A bullet passed flat is a message nobody reads.
#
# cli_abort()'s `...` goes to rlang::abort(), where a named argument becomes a
# field of the condition. `cli_abort("title", "x" = "detail")` therefore stores
# the detail in e$x and prints only the title. Two calls did this. The
# assertion that matters is the one on e$x: the wording may change, the fact
# that the bullet reaches the message must not.

test_that("the bullets of resolve_location reach the message", {
  err <- expect_error(officer:::resolve_location(TRUE), class = "rlang_error")
  expect_null(err$x)
  expect_match(cli::ansi_strip(conditionMessage(err)), "character or a numeric")
})

test_that("the bullet of slide_visible reaches the message", {
  x <- read_pptx()
  x <- add_slide(x, "Title and Content", "Office Theme")
  x <- add_slide(x, "Title and Content", "Office Theme")
  err <- expect_error(
    slide_visible(x, hide = c(1, 2), show = c(1, 2)),
    class = "rlang_error"
  )
  expect_null(err$x)
  expect_match(cli::ansi_strip(conditionMessage(err)), "mutually exclusive")
})

test_that("a single overlap between hide and show is refused", {
  # The check was `length(idx_in_both) > 1`, so one index asked to be both
  # hidden and shown went through, and `show` won in silence because it is
  # applied second -- measured: hide = 1 alone gives FALSE, hide = 1 with
  # show = 1 gave TRUE. The function's own message says the indexes must be
  # mutually exclusive, so the check contradicted it.
  x <- read_pptx()
  for (i in 1:3) {
    x <- add_slide(x, "Title and Content", "Office Theme")
  }

  expect_error(slide_visible(x, hide = 1, show = 1), "Overlap between indexes")
  expect_error(
    slide_visible(x, hide = c(1, 2), show = 2),
    "Overlap between indexes"
  )

  # Disjoint indexes still pass, which is what the check is there to allow.
  expect_equal(
    slide_visible(slide_visible(x, hide = c(1, 2), show = 3)),
    c(FALSE, FALSE, TRUE)
  )
})

test_that("ph_location_id tells its three refusals apart", {
  expect_match(
    cli::ansi_strip(conditionMessage(expect_error(ph_location_id(NULL)))),
    "NULL"
  )
  expect_match(
    cli::ansi_strip(conditionMessage(expect_error(ph_location_id(integer(0))))),
    "is empty"
  )
  expect_match(
    cli::ansi_strip(conditionMessage(expect_error(ph_location_id(NA)))),
    "is NA"
  )
})

test_that("a refused ph type points at the layout rather than the type list", {
  err <- expect_error(ph_location_type("corps"), class = "rlang_error")
  msg <- cli::ansi_strip(conditionMessage(err))
  expect_match(msg, "corps")
  expect_match(msg, "layout_properties")
})

test_that("a layout with no placeholder does not print an empty name", {
  skip_if_not(
    file.exists(test_path("docs_dir/test-no-placeholders-in-layout.pptx"))
  )
  x <- read_pptx(test_path("docs_dir/test-no-placeholders-in-layout.pptx"))
  err <- expect_error(
    add_slide(x, "layout_without_placeholders", xxx = "abc"),
    class = "rlang_error"
  )
  msg <- cli::ansi_strip(conditionMessage(err))
  # `layout` is character(0) at that point -- xfrm holds the shapes of a slide
  # that has none -- and cli renders an empty vector as nothing, so the value
  # is left out rather than leaving a hole in the sentence.
  expect_false(grepl("Layout  has", msg, fixed = TRUE))
  expect_match(msg, "plot_layout_properties")
})

# The two check families of formatting_properties.R say the same thing.
#
# One stores what it checks (`check_set_*`, used by fp_cell, fp_par,
# fp_border), the other only checks (`is_color` and the three beside it, used
# by fp_text). Six of the package's ten duplicated texts were one sentence
# written once in each. The assertion that matters is not the wording: it is
# that the same mistake gets the same answer whichever family sees it.
test_that("both check families answer the same way for the same mistake", {
  familles <- list(
    colour = list(
      function() fp_text(color = "glop"),
      function() fp_cell(background.color = "glop")
    ),
    bool = list(
      function() fp_text(bold = "oui"),
      function() fp_par(page_break_before = "oui")
    ),
    string = list(
      function() fp_text(font.family = 42),
      function() fp_cell(text.direction = 42)
    )
  )
  for (nom in names(familles)) {
    messages <- vapply(
      familles[[nom]],
      function(appel) {
        e <- tryCatch(appel(), error = function(e) e)
        cli::ansi_strip(conditionMessage(e))
      },
      character(1)
    )
    # The argument differs, so only the sentence that states the rule is
    # compared: the second line of each message.
    regles <- vapply(strsplit(messages, "\n"), `[`, character(1), 2)
    expect_equal(regles[[1]], regles[[2]], info = nom)
  }
})

test_that("a refused value is shown, and the function called is named", {
  e <- expect_error(fp_text(color = "bleu ciel"), class = "rlang_error")
  expect_match(
    cli::ansi_strip(conditionMessage(e)),
    '"bleu ciel"',
    fixed = TRUE
  )
  # `call. = FALSE` used to drop this, so the reader saw "color must be a
  # valid color." with no way of knowing which call had raised it.
  expect_equal(deparse(e$call)[1], 'fp_text(color = "bleu ciel")')

  e <- expect_error(fp_cell(border.top = "solid"), class = "rlang_error")
  expect_match(cli::ansi_strip(conditionMessage(e)), "officer::fp_border")
  expect_equal(deparse(e$call)[1], 'fp_cell(border.top = "solid")')
})

test_that("a brace in a refused value is not read as cli markup", {
  # The value reaches the message through {.val {value}}; pasted into the text
  # instead, "{plot}" would be taken for an interpolation and cli would raise
  # its own error over ours, which is what happens elsewhere in the package
  # (see the fiche: four messages paste a value that may hold a brace).
  for (valeur in c("{plot}", "{{deux}}", "{.emph bombe}")) {
    e <- tryCatch(fp_text(color = valeur), error = function(e) e)
    expect_s3_class(e, "rlang_error")
    expect_match(
      cli::ansi_strip(conditionMessage(e)),
      valeur,
      fixed = TRUE
    )
  }
})

test_that("a value of the wrong type says what it got", {
  expect_match(
    cli::ansi_strip(conditionMessage(
      tryCatch(fp_text(font.size = "grand"), error = function(e) e)
    )),
    "but got a string"
  )
})

test_that("a vector is refused for its length, not by a coercion error", {
  # The refusal is right and stays: these functions are not vectorised. What
  # was wrong was the reason shown. `is.na()` answers once per element and `||`
  # has wanted a length of 1 since R 4.3, so the length test written in the
  # same condition was never reached, and R raised "'length = 2' in coercion
  # to 'logical(1)'" instead -- naming neither the argument nor the function.
  deux <- list(
    function() fp_text(font.size = c(10, 12)),
    function() fp_text(bold = c(TRUE, FALSE)),
    function() fp_text(font.family = c("a", "b")),
    function() fp_text(color = c("red", "blue")),
    function() fp_cell(margin.top = c(1, 2)),
    function() fp_cell(background.color = c("red", "blue")),
    function() fp_border(width = c(1, 2))
  )
  for (appel in deux) {
    e <- tryCatch(appel(), error = function(e) e)
    message <- cli::ansi_strip(conditionMessage(e))
    expect_match(message, "holds 2 values")
    expect_false(grepl("coercion", message))
  }

  # Length zero takes the same road: is.color() also answers per element, and
  # character(0) reached it before this, giving "missing value where
  # TRUE/FALSE needed".
  for (appel in list(
    function() fp_text(color = character(0)),
    function() fp_text(color = NULL),
    function() fp_border(width = numeric(0))
  )) {
    e <- tryCatch(appel(), error = function(e) e)
    expect_match(cli::ansi_strip(conditionMessage(e)), "holds 0 values")
  }

  # A choice says it in its own words, since it carries the list of choices.
  expect_match(
    cli::ansi_strip(conditionMessage(
      tryCatch(fp_par(text.align = c("left", "right")), error = function(e) e)
    )),
    "Expected a single string"
  )
})

# Warnings ----

test_that("no warning is raised with bare warning()", {
  # cli_warn() carries bullets, interpolates with {} instead of pasting, and
  # can name the call. The 7 bare warning() calls that were left said the
  # least of any message in the package: no value, no way out, no caller.
  fichiers <- list.files(
    test_path("..", "..", "R"),
    pattern = "[.]R$",
    full.names = TRUE
  )
  skip_if_not(length(fichiers) > 0, "sources not beside the tests")
  nus <- unlist(lapply(fichiers, function(f) {
    lignes <- readLines(f, warn = FALSE)
    lignes <- lignes[grepl("[^._a-zA-Z]warning\\(", lignes)]
    if (length(lignes)) paste0(basename(f), ": ", trimws(lignes)) else NULL
  }))
  expect_equal(nus, NULL)
})

test_that("a replacement that matched nothing names the function that shows why", {
  doc <- read_docx()
  w <- tryCatch(
    body_replace_all_text(doc, "{plot}", "other"),
    warning = function(w) w
  )
  message <- cli::ansi_strip(conditionMessage(w))
  # The brace reaches the message through {.val}; pasted in, cli would read it
  # as an interpolation and raise its own error over ours.
  expect_match(message, "{plot}", fixed = TRUE)
  # Word splitting one word across runs is the commonest cause, and
  # docx_show_chunk() is documented as the way to see it. The warning used to
  # name neither.
  expect_match(message, "docx_show_chunk")
  expect_match(message, "warn = FALSE", fixed = TRUE)
})

test_that("a core property says what the value was, not only what it is not", {
  w <- tryCatch(
    set_doc_properties(read_docx(), title = 42),
    warning = function(w) w
  )
  message <- cli::ansi_strip(conditionMessage(w))
  expect_match(message, "`title`", fixed = TRUE)
  expect_match(message, "a number")
})

# An argument with no effect ----

test_that("update.fp_par() applies line_spacing and tabs", {
  # Neither was declared in the signature, so both went into `...` and were
  # dropped without a word: update(x, line_spacing = 2) left <w:spacing> at
  # 240 twips while fp_par(line_spacing = 2) wrote 480. Measured 2026-12-16 on
  # the XML, found by a case of the message-reading scripts that produced no
  # message where one was expected.
  x <- update(fp_par(), line_spacing = 2)
  expect_equal(x$line_spacing, 2)
  expect_match(to_wml(x), 'w:line="480"')

  tq <- fp_tabs(fp_tab(pos = 2, style = "decimal"))
  expect_match(to_wml(update(fp_par(), tabs = tq)), "<w:tabs>", fixed = TRUE)

  # And they are checked on this road too, not only in the constructor.
  expect_error(update(fp_par(), line_spacing = "x"), "but got a string")
  expect_error(update(fp_par(), tabs = "x"), "Expected <fp_tabs>")
})

test_that("an argument no update method knows is reported", {
  # chkDots() is used 49 times in the package and was in none of the four
  # update methods, which is how two arguments could be dropped in silence.
  for (objet in list(fp_par(), fp_text(), fp_cell(), fp_border())) {
    expect_warning(
      update(objet, pas_un_argument = 1),
      "pas_un_argument"
    )
  }
})

test_that("fp_par() checks keep_with_next and tabs, as update() does", {
  # The constructor wrote `out$keep_with_next <- keep_with_next` straight,
  # one line above a check_set_bool() on page_break_before. So
  # keep_with_next = "oui" was stored as a string and the paragraph came out
  # WITHOUT <w:keepNext/> -- the opposite of what was asked, silently.
  expect_error(fp_par(keep_with_next = "oui"), "Expected `TRUE` or `FALSE`")
  expect_error(fp_par(keep_with_next = 1), "Expected `TRUE` or `FALSE`")
  expect_match(
    to_wml(fp_par(keep_with_next = TRUE)),
    "<w:keepNext/>",
    fixed = TRUE
  )

  # tabs was not checked either, and the error only came at writing time:
  # "no applicable method for 'to_wml' applied to an object of class
  # character", which names neither the argument nor fp_tabs().
  expect_error(fp_par(tabs = "absurde"), "Expected <fp_tabs>")
  expect_error(fp_par(tabs = "absurde"), "officer::fp_tabs")
})

# Pouring an external docx ----

test_that("block_pour_docx() says which character of the path it refuses", {
  # The four messages were bare stop() calls whose text wrapped the path in
  # literal braces -- "file {path} does not exist." -- which a careless move to
  # cli would have read as markup.
  tmp <- tempfile(fileext = ".docx")
  file.create(tmp)

  expect_error(block_pour_docx(tempfile(fileext = ".docx")), "No such file")
  expect_error(block_pour_docx(tmp), NA)

  pdf <- tempfile(fileext = ".pdf")
  file.create(pdf)
  expect_error(block_pour_docx(pdf), 'Only a ".docx" file')

  # The whole path goes into the r:id attribute, so `&` was refused -- but the
  # message said "please rename your file" while the character may sit in a
  # FOLDER, where renaming the file changes nothing. Measured 2026-12-16.
  d <- file.path(tempdir(), "dossier & co")
  dir.create(d, showWarnings = FALSE)
  avec_et <- file.path(d, "x.docx")
  file.create(avec_et)
  expect_error(block_pour_docx(avec_et), "Every folder of the path counts")

  # Three characters as harmful as `&` were not checked at all, and reached
  # xml2: "attributes construct error [65]", naming neither file nor cause.
  #
  # Not on Windows, which forbids " < > in a file name: file.create() fails
  # there, so block_pour_docx() rejects the path for not existing rather than
  # for the character, and the case the check guards against cannot be built.
  skip_on_os("windows")
  for (ch in c('guillemet".docx', "chevron<.docx", "chevron>.docx")) {
    p <- file.path(tempdir(), ch)
    file.create(p)
    expect_error(block_pour_docx(p), "cannot be written in the document")
  }
})

test_that("block_pour_docx() refuses a space in the file name, not in a folder", {
  # Only the file name becomes the name of a part of the package, so a folder
  # of the path may hold a space. Measured on 2026-12-16 and judged in Word:
  # the poured content came out between the paragraphs around it.
  d <- file.path(tempdir(), "mon dossier")
  dir.create(d, showWarnings = FALSE)
  ok <- file.path(d, "sansespace.docx")
  file.create(ok)
  expect_error(block_pour_docx(ok), NA)

  ko <- file.path(d, "avec espace.docx")
  file.create(ko)
  expect_error(block_pour_docx(ko), "holds a space")
  expect_error(block_pour_docx(ko), "a folder of the path may hold a space")
})

# Runs, sections and blocks ----

test_that("a run that is not a run says what it got, and what makes one", {
  # The same sentence stood in run_bookmark() and run_comment(), named ftext
  # alone where four functions make a run, and showed nothing of the value.
  for (appel in list(
    function() run_bookmark("bk", 42),
    function() run_comment(fp_text(), list("a", "b"), fp_text())
  )) {
    e <- tryCatch(appel(), error = function(e) e)
    expect_match(conditionMessage(e), "Expected a run, or a list of runs")
    expect_match(conditionMessage(e), "officer::ftext")
    expect_match(conditionMessage(e), "officer::run_autonum")
  }
})

test_that("prop_section() names the function that makes each of its parts", {
  # Nine bare stop() calls, six of them the same sentence with another name
  # pasted in, and none saying how to make the object that was wanted.
  attendus <- list(
    header_default = "officer::block_list",
    footer_first = "officer::block_list",
    page_size = "officer::page_size",
    page_margins = "officer::page_mar",
    section_columns = "officer::section_columns"
  )
  for (arg in names(attendus)) {
    e <- tryCatch(
      do.call(prop_section, setNames(list("du texte"), arg)),
      error = function(e) e
    )
    expect_match(conditionMessage(e), attendus[[arg]], fixed = TRUE)
    expect_match(conditionMessage(e), "Expected `NULL` or", fixed = TRUE)
  }
  # NULL is what the signature defaults to, so it must stay accepted.
  expect_error(prop_section(header_default = NULL), NA)
})

test_that("a value out of a fixed list shows the list", {
  # "type must be one of continuous, evenPage, ..." was one of three ways this
  # package said the same thing, and the only one that showed nothing of the
  # value received.
  expect_error(prop_section(type = "glop"), '"glop" is not one of')
  expect_error(prop_section(type = 3), "but got a number")
  expect_error(table_layout(type = "glop"), '"autofit" or "fixed"')
  expect_error(table_width(unit = "cm"), '"in" or "pct"')
})

test_that("external_img() says which file is missing, whatever it was given", {
  # file.exists() raises "invalid 'file' argument" on a non-character, so the
  # check was never reached for a wrong type -- and neither was the helper's
  # own file.exists(), which had the same flaw when it was first written.
  for (v in list(42, NULL, list("a"), NA)) {
    expect_error(external_img(v), "Expected a file name, or a relationship id")
    expect_error(
      floating_external_img(v),
      "Expected a file name, or a relationship id"
    )
  }
  expect_error(external_img("pas-la.png"), "No such file")
  expect_error(external_img(c("a.png", "b.png")), "'a.png' and 'b.png'")
  # A relationship id is the other accepted form.
  expect_error(external_img("rId3"), NA)
})

test_that("two lists of different lengths say both lengths", {
  # The message read "different lenghts." -- a typo a user could read.
  expect_error(
    unordered_list(str_list = c("a", "b", "c"), level_list = c(1, 2)),
    "`str_list` holds 3 values and `level_list` 2"
  )
  expect_error(section_columns(widths = 2.5), "needs at least 2")
  expect_error(table_stylenames(list("Normal")), "has no names")
})

# Writing the file ----

test_that("a document that cannot be written says why, and where", {
  skip_on_os("windows") # chmod has no such effect there

  dossier <- file.path(tempdir(), "lecture-seule-officer")
  dir.create(dossier, showWarnings = FALSE)
  on.exit(
    {
      Sys.chmod(dossier, "700")
      unlink(dossier, recursive = TRUE, force = TRUE)
    },
    add = TRUE
  )

  # A folder that exists but cannot be written. absolute_path() called cat()
  # unguarded, so this answered "cannot open the connection", naming neither
  # the file nor the folder. Measured 2026-12-16.
  Sys.chmod(dossier, "500")
  cible <- file.path(dossier, "x.docx")
  e <- tryCatch(print(read_docx(), target = cible), error = function(e) e)
  expect_match(conditionMessage(e), "Cannot write")
  expect_match(conditionMessage(e), "is not writable")
  expect_false(grepl("cannot open the connection", conditionMessage(e)))

  # A file that exists and cannot be written. This fell through to zip:
  # "Cannot open zip file ... @rzip.c:198 (R_zip_error_handler)".
  Sys.chmod(dossier, "700")
  fichier <- file.path(dossier, "existe.docx")
  file.create(fichier)
  Sys.chmod(fichier, "400")
  e <- tryCatch(print(read_docx(), target = fichier), error = function(e) e)
  expect_match(conditionMessage(e), "exists and is not writable")
  # The hint that names Word belongs here, where the file is in the way.
  expect_match(conditionMessage(e), "open in Word or PowerPoint")
})

test_that("the Word hint is not given where it cannot apply", {
  # A folder that does not exist has nothing to do with an open document, and
  # a hint that cannot apply makes the reader doubt the rest.
  e <- tryCatch(
    print(
      read_docx(),
      target = file.path(tempdir(), "pas-la-du-tout", "x.docx")
    ),
    error = function(e) e
  )
  expect_match(conditionMessage(e), "does not exist")
  expect_false(grepl("open in Word", conditionMessage(e)))
})

# The cursor ----

test_that("a bookmark the cursor cannot be set on explains why", {
  # "does not end in the same paragraph (or is on the whole paragraph)" put two
  # situations in one sentence and explained neither. Reproduced 2026-12-16 by
  # moving the bookmarkEnd into the next paragraph, which is what Word writes
  # for a selection spanning two.
  doc <- read_docx()
  for (i in 1:3) {
    doc <- body_add_par(doc, paste("P", i), style = "Normal")
  }
  doc <- cursor_reach_index(doc, 1)
  doc <- body_bookmark(doc, "sur_deux")

  body <- xml2::xml_find_first(doc$doc_obj$get(), "/w:document/w:body")
  fin <- xml2::xml_find_first(body, "//w:bookmarkEnd")
  xml2::xml_add_child(xml2::xml_find_all(body, "./w:p")[2], fin)
  xml2::xml_remove(fin)

  e <- tryCatch(cursor_bookmark(doc, "sur_deux"), error = function(e) e)
  expect_match(
    conditionMessage(e),
    "starts in one paragraph and ends in another"
  )
  expect_match(conditionMessage(e), "body_replace_text_at_bkm", fixed = TRUE)

  # A bookmark that is simply absent is answered elsewhere, and already names
  # the bookmarks the document does hold.
  e <- tryCatch(cursor_bookmark(doc, "jamais_pose"), error = function(e) e)
  expect_match(conditionMessage(e), "Cannot find bookmark")
  expect_match(conditionMessage(e), "docx_bookmarks", fixed = TRUE)
})

test_that("an index out of range shows the range", {
  doc <- read_docx()
  for (i in 1:3) {
    doc <- body_add_par(doc, paste("P", i), style = "Normal")
  }

  expect_error(cursor_reach_index(doc, 99), "An index runs from 1 to 3")
  expect_error(cursor_reach_index(doc, 0), "the document holds 3 elements")
  # Neither of these was checked: "trois" and c(1, 2) reached between().
  expect_error(cursor_reach_index(doc, "trois"), "but got a string")
  expect_error(cursor_reach_index(doc, c(1, 2)), "Expected a single number")

  # An empty document says what to do, not only what is wrong.
  expect_error(cursor_reach_index(read_docx(), 1), "holds no element")
  expect_error(cursor_reach_index(read_docx(), 1), "body_add_par", fixed = TRUE)
})

# RTF styles and colours ----

test_that("an unknown RTF style lists the styles the document holds", {
  # resolve_rtf_style() named rtf_styles_info() as the way to list them while
  # holding the list itself, in x$styles$style_id. rtf_set_paragraph_style(),
  # a few hundred lines below in the same file, did list them: same problem,
  # two answers.
  doc <- rtf_set_paragraph_style(
    rtf_doc(),
    style_id = "titre",
    style_name = "Titre"
  )

  e <- tryCatch(rtf_add(doc, fpar("x"), style = "pas_la"), error = function(e) {
    e
  })
  expect_match(conditionMessage(e), "Cannot find style")
  expect_match(conditionMessage(e), "titre")
  expect_match(conditionMessage(e), "Normal")

  expect_error(rtf_add(doc, fpar("x"), style = 42), "but got a number")
  expect_error(
    rtf_add(doc, fpar("x"), style = c("titre", "Normal")),
    "holds 2 values"
  )
  expect_error(rtf_add(doc, fpar("x"), style = "titre"), NA)
})

test_that("an unsupported highlight names the colour that was asked for", {
  # The message showed "%ftshading:orange%", an internal marker the caller
  # never wrote, where they had written fp_text(shading.color = "orange").
  e <- tryCatch(
    print(
      rtf_add(rtf_doc(), fpar(ftext("x", fp_text(shading.color = "orange")))),
      target = tempfile(fileext = ".rtf")
    ),
    error = function(e) e
  )
  expect_match(conditionMessage(e), 'highlight colour "orange"')
  expect_false(grepl("ftshading", conditionMessage(e)))
  # The way out, measured on the written file: a free colour on the text is
  # written, entering the colour table with a \cf applied.
  expect_match(conditionMessage(e), "fp_text(color", fixed = TRUE)

  # "#8B8000" is in the list because RTF has no name for that dark yellow.
  expect_error(
    print(
      rtf_add(rtf_doc(), fpar(ftext("x", fp_text(shading.color = "#8B8000")))),
      target = tempfile(fileext = ".rtf")
    ),
    NA
  )
})

# The anchor of a drawing in a sheet ----

test_that("a bad anchor says which of its faults it has", {
  # Three different mistakes shared one message, "`anchor` must be a single
  # string like \"B2\" or \"B2:H20\"", and none showed the value. The
  # cli_abort two lines below, for a malformed reference, already did.
  x <- add_sheet(read_xlsx(), "F1")
  img <- tempfile(fileext = ".png")
  png(img, width = 200, height = 200)
  graphics::par(mar = c(0, 0, 0, 0))
  graphics::plot.new()
  grDevices::dev.off()

  pose <- function(a) {
    sheet_add_drawing(x, sheet = "F1", value = external_img(img), anchor = a)
  }
  expect_error(pose(42), "but got a number")
  expect_error(pose(c("B2", "C3")), "holds 2 values")
  expect_error(pose(""), "the empty string")
  expect_error(pose("B2:"), '"B2:" is not a range of two cells')
  expect_error(pose("B2:C3:D4"), "is not a range of two cells")
  expect_error(pose("2B"), "letters then digits")
})

test_that("each form of anchor writes the envelope it promises", {
  # Measured on the written file, which is also what makes the hint in the
  # message true: NULL fixes the drawing, one cell moves it, a range moves and
  # sizes it. Three earlier attempts at this measurement were wrong -- a
  # pattern missing "absoluteAnchor", then a workbook reused across the loop,
  # whose R6 parts kept adding to one drawing1.xml.
  img <- tempfile(fileext = ".png")
  png(img, width = 200, height = 200)
  graphics::par(mar = c(0, 0, 0, 0))
  graphics::plot.new()
  grDevices::dev.off()

  attendu <- list(
    "xdr:absoluteAnchor",
    "xdr:oneCellAnchor",
    "xdr:twoCellAnchor"
  )
  for (i in seq_along(attendu)) {
    a <- list(NULL, "B2", "B2:H20")[[i]]
    x <- add_sheet(read_xlsx(), "F1") # a fresh one: these parts are mutable
    f <- tempfile(fileext = ".xlsx")
    print(
      sheet_add_drawing(x, sheet = "F1", value = external_img(img), anchor = a),
      target = f
    )
    u <- tempfile()
    unzip(f, exdir = u)
    d <- list.files(u, "drawing1[.]xml$", recursive = TRUE, full.names = TRUE)
    xml <- paste(readLines(d[1], warn = FALSE), collapse = "")
    expect_match(xml, attendu[[i]], fixed = TRUE)
  }
})

# Base64 ----

test_that("the round trip holds for the empty string", {
  # as_base64("") gives "", and from_base64("") raised: the check was
  # all(nchar(raw) < 1), and all() of nothing is TRUE, so an empty raw vector
  # was read as a failed decoding. The documentation promises a vector of the
  # same length, and an example shows the round trip. Measured 2026-12-16.
  expect_equal(as_base64(""), "")
  expect_equal(from_base64(""), "")
  expect_equal(from_base64(as_base64("")), "")
  expect_equal(
    from_base64(as_base64(c("hello", NA, "world"))),
    c("hello", NA, "world")
  )
  expect_equal(from_base64(as_base64(c("", "a", NA))), c("", "a", NA))
})

test_that("a Base64 element that cannot be decoded is not pasted whole", {
  # A Base64 string is as long as the file it holds. A 400x400 png gave a
  # message of 6416 characters; a 2 MB image would give one of nearly three
  # million.
  long <- paste(rep("A", 500), collapse = "")
  long <- paste0(substr(long, 1, 494), "@@@@@@")
  e <- tryCatch(from_base64(long), error = function(e) e)
  expect_lt(nchar(conditionMessage(e)), 250)
  expect_match(conditionMessage(e), "500 characters")
  expect_match(conditionMessage(e), "...", fixed = TRUE)

  # A short one is shown whole, there being nothing to spare.
  e <- tryCatch(from_base64("pas du base64 !!"), error = function(e) e)
  expect_match(conditionMessage(e), '"pas du base64 !!" is not Base64')
  expect_false(grepl("characters", conditionMessage(e)))
})

# Shapes of a slide ----

test_that("a shape that cannot be found lists what the slide holds", {
  # slide_summary() is called two lines above the four messages, and knows
  # what is there; none of them said it. Measured 2026-12-16.
  x <- add_slide(read_pptx(), "Title and Content", "Office Theme")
  x <- ph_with(x, "un titre", location = ph_location_type(type = "title"))
  x <- ph_with(x, "du corps", location = ph_location_type(type = "body"))

  expect_error(ph_remove(x, type = "ftr"), '"title" and "body"')
  expect_error(ph_remove(x, ph_label = "pas la"), "Content Placeholder 2")
  expect_error(ph_remove(x, type = "ftr"), "slide_summary")
})

test_that("an id that names no shape says the range, and NULL says so", {
  # "no shape with label 'Title 1'and with id  has been found" -- the missing
  # space and the hole where a NULL id went were both visible to the caller.
  x <- add_slide(read_pptx(), "Title and Content", "Office Theme")
  x <- ph_with(x, "un titre", location = ph_location_type(type = "title"))

  expect_error(ph_remove(x, type = "title", id = 5), "`id` is 5")
  expect_error(ph_remove(x, type = "title", id = 5), "runs from 1 to 1")
  expect_error(ph_remove(x, type = "title", id = NULL), "is `NULL`")
  expect_error(ph_remove(x, ph_label = "Title 1", id = 5), "and this `id`")
  # The space that was missing: "label 'Title 1'and with id 5".
  expect_false(grepl(
    "'and",
    tryCatch(
      ph_remove(x, ph_label = "Title 1", id = 5),
      error = function(e) conditionMessage(e)
    )
  ))
})

test_that("a ph_location passed as a type names the function that takes one", {
  # ph_with() takes location = ph_location_type(...), ph_remove() takes
  # type = "body". The old message pasted the whole object:
  # "no shape of type 'ftr''NULL''TRUE''TRUE''NULL''NULL' has been found".
  x <- add_slide(read_pptx(), "Title and Content", "Office Theme")
  x <- ph_with(x, "un titre", location = ph_location_type(type = "title"))

  e <- tryCatch(
    ph_remove(x, type = ph_location_type(type = "ftr")),
    error = function(e) conditionMessage(e)
  )
  expect_match(e, "<location_type> object")
  expect_match(e, "takes `location`")
  expect_false(grepl("'TRUE'", e))
})

# Styles ----

test_that("an unknown style lists what the document holds, and bounds the list", {
  # Five messages had styles_info() or x$styles in hand on the line above and
  # gave neither. A corporate template can hold hundreds of styles, so the
  # list is bounded, as the base64 message taught.
  d <- read_docx()
  expect_error(
    change_styles(d, mapstyles = list("Normal" = "PasLa")),
    'Unknown style: "PasLa"'
  )
  expect_error(
    change_styles(d, mapstyles = list("Normal" = "PasLa")),
    "styles_info"
  )
  expect_error(
    change_styles(d, mapstyles = list("Normal" = c("PasLa", "NonPlus"))),
    "Unknown styles:"
  )
  expect_error(
    body_add_caption(d, block_caption("Une legende", style = "PasLa")),
    "Unknown style:"
  )
  # get_style_id() names the type it looked in.
  expect_error(
    body_add_fpar(d, fpar("x"), style = "PasLa"),
    "Unknown paragraph style:"
  )

  # The message says how many there are rather than naming them all.
  e <- tryCatch(
    change_styles(d, mapstyles = list("Normal" = "PasLa")),
    error = function(e) conditionMessage(e)
  )
  expect_match(e, "It holds [0-9]+, among them")
})

# The last of the bare stop() calls ----

test_that("a document read with the wrong extension says which one is expected", {
  f <- tempfile(fileext = ".doc")
  writeLines("x", f)
  expect_error(read_docx(f), "ends in .\\.docx.")
  expect_error(read_docx(f), "saved as .\\.docx. in Word")

  g <- tempfile(fileext = ".ppt")
  writeLines("x", g)
  expect_error(read_pptx(g), "ends in .\\.pptx.")
})

test_that("fp_tabs() says which of its arguments are not tabs", {
  # cli reads the most recent vector interpolation, so qty() comes first:
  # without it, one wrong argument read as "Arguments 2 are not <fp_tab>".
  expect_error(fp_tabs(fp_tab(pos = 1), 42), "Argument 2 is not")
  expect_error(fp_tabs(42, "a"), "Arguments 1 and 2 are not")
  expect_error(fp_tabs(42), "fp_tab\\(\\)` makes one")
})

test_that("a bookmark with a forbidden character says which are allowed", {
  expect_error(run_bookmark("mon signet !", ftext("x")), "cannot hold")
  expect_error(run_bookmark("mon signet !", ftext("x")), "letters, digits")
  expect_silent(run_bookmark("mon_signet-1", ftext("x")))
})

test_that("a geometry that is not one goes through the shared choice message", {
  expect_error(check_set_geom("absurde"), '"absurde" is not one of')
  expect_error(check_set_geom("absurde"), '"rect"')
})

test_that("a format with no reference document says so, latex included", {
  # "latex" is detected four lines above and refused here, so a LaTeX document
  # got "format must be have value 'docx', 'pptx' or 'html'", broken grammar
  # included. Measured 2026-12-16.
  skip_if_not_installed("rmarkdown")
  expect_error(get_reference_value("latex"), "No reference document")
  expect_error(
    get_reference_value("latex"),
    "takes its styling from a template"
  )
  expect_error(get_reference_value(c("a", "b")), "holds 2 values")
})

# A default that failed its own argument check ----

test_that("shape_properties_tags() can be called with no argument", {
  # Its default was ln = sp_line(lwd = 0, linecmpd = "solid", ...), and "solid"
  # is not a value of linecmpd -- the set is sng, dbl, tri, thinThick,
  # thickThin -- so the exported function could not be called at all. It would
  # also have written cmpd="solid", which DrawingML's ST_CompoundLine does not
  # allow. R evaluates defaults lazily, which is why to_pml.external_img
  # carried the same one without failing. Measured 2026-12-16.
  expect_no_error(shape_properties_tags())
  expect_match(shape_properties_tags(), 'cmpd="sng"', fixed = TRUE)
  expect_false(grepl('cmpd="solid"', shape_properties_tags(), fixed = TRUE))

  # Every default of every exported function, called with no argument, must at
  # least get past its own checks -- a cheap test that this one escaped.
  expect_no_error(sp_line())
  expect_no_error(sp_lineend())
})

# A layout or master the presentation does not know ----

test_that("layout_properties() says an unknown name rather than yielding nothing", {
  x <- read_pptx()

  # It used to filter by subset, so a misspelling gave zero rows without a
  # word, and the caller read it as "this layout holds no placeholder".
  expect_error(
    layout_properties(x, layout = "PasUnLayout"),
    "Unknown layout"
  )
  expect_error(
    layout_properties(x, layout = "PasUnLayout"),
    "Title and Content"
  )
  expect_error(
    layout_properties(x, master = "PasUnMaster"),
    "Unknown master"
  )
  expect_error(
    layout_properties(x, layout = "Title and Content", master = "PasUnMaster"),
    "Unknown master"
  )

  # What was valid stays valid, and silent.
  expect_no_error(layout_properties(x))
  expect_no_error(layout_properties(x, layout = "Title and Content"))
  expect_no_error(
    layout_properties(x, layout = "Title and Content", master = "Office Theme")
  )
  expect_gt(nrow(layout_properties(x, layout = "Title and Content")), 0)
})

test_that("layout_properties() lets a layout with no placeholder through", {
  skip_if_not(
    file.exists(test_path("docs_dir/test-no-placeholders-in-layout.pptx"))
  )
  # The check reads get_metadata(), which declares every layout, and not
  # get_xfrm_data(), which holds only those that have placeholders: a layout
  # with none is real, and must still answer with zero rows.
  x <- read_pptx(test_path("docs_dir/test-no-placeholders-in-layout.pptx"))
  expect_no_error(
    lp <- layout_properties(x, layout = "layout_without_placeholders")
  )
  expect_equal(nrow(lp), 0L)
})

test_that("get_reference_value() refuses a LaTeX output where it detects it", {
  on.exit(knitr::opts_knit$set(rmarkdown.pandoc.to = NULL), add = TRUE)

  # The branch used to set format <- "latex" and have the next check refuse it.
  # Pandoc reads --reference-doc for docx, pptx and odt only, so there is
  # nothing to return; refusing it where it is detected keeps the message true,
  # whereas removing the branch would answer "Cannot tell which format is being
  # rendered", which is false.
  knitr::opts_knit$set(rmarkdown.pandoc.to = "latex")
  expect_error(
    get_reference_value(),
    "No reference document for a latex output"
  )
  expect_error(get_reference_value(), "template")

  knitr::opts_knit$set(rmarkdown.pandoc.to = "beamer")
  expect_error(get_reference_value(), "Cannot tell which format")

  # An explicit format reaches the same message, and a format that is neither
  # LaTeX nor a reference-doc format gets the generic one -- it used to be told
  # about LaTeX templates, which say nothing about an .odt.
  knitr::opts_knit$set(rmarkdown.pandoc.to = NULL)
  expect_error(
    get_reference_value("pdf"),
    "No reference document for a pdf output"
  )
  expect_error(
    get_reference_value("odt"),
    "No reference document for this format"
  )
  expect_false(grepl(
    "LaTeX|template",
    cli::ansi_strip(conditionMessage(
      expect_error(get_reference_value("odt"))
    ))
  ))
})

test_that("layout_properties() checks its first argument", {
  # It went straight to x$slideLayouts, so the message blamed an internal
  # field: "$ operator is invalid for atomic vectors" for a number, "attempt
  # to apply non-function" for NULL.
  expect_error(layout_properties(42), "Incorrect input for")
  expect_error(layout_properties(42), "rpptx")
  expect_error(layout_properties("a path"), "Incorrect input for")
  expect_error(layout_properties(NULL), "Incorrect input for")
  expect_error(layout_properties(read_docx()), "Incorrect input for")

  # And a presentation still answers.
  expect_no_error(layout_properties(read_pptx()))
  expect_gt(nrow(layout_properties(read_pptx())), 0)
})

# A function that returned a data.frame, or NULL, depending on content ----

test_that("pptx_summary() always answers with a data.frame", {
  # do.call(rbind, list()) is NULL, and rbind_match_columns() drops every
  # zero-row frame before stacking, so a presentation without content used to
  # get NULL where one with content got a data.frame -- a change of type, not
  # of value.
  sans_diapo <- pptx_summary(read_pptx())
  expect_s3_class(sans_diapo, "data.frame")
  expect_equal(nrow(sans_diapo), 0L)
  expect_true(all(c("id", "content_type", "slide_id") %in% names(sans_diapo)))

  diapo_nue <- pptx_summary(
    add_slide(read_pptx(), "Title and Content", "Office Theme")
  )
  expect_s3_class(diapo_nue, "data.frame")
  expect_equal(nrow(diapo_nue), 0L)
  expect_true(all(c("id", "content_type", "slide_id") %in% names(diapo_nue)))

  # $column keeps answering, which is what the callers rely on.
  expect_false(is.null(sans_diapo$content_type))
  expect_length(sans_diapo$content_type, 0L)

  # And content still comes through.
  avec <- ph_with(
    add_slide(read_pptx(), "Title and Content", "Office Theme"),
    "du texte",
    ph_location_type("body")
  )
  expect_gt(nrow(pptx_summary(avec)), 0)
})

test_that("as.matrix.rpptx() reaches its own message", {
  # It used to die on "argument is of length zero" -- nrow(NULL) is NULL, and
  # if (NULL == 0) raises -- two lines above the message that says the right
  # thing.
  expect_error(as.matrix(read_pptx()), "No tables to extract")
  expect_error(
    as.matrix(add_slide(read_pptx(), "Title and Content", "Office Theme")),
    "No tables to extract"
  )
  expect_error(as.matrix(read_pptx()), "pptx_summary")

  # A presentation that holds a table still yields its matrix.
  avec_tbl <- ph_with(
    add_slide(read_pptx(), "Title and Content", "Office Theme"),
    data.frame(a = 1:2, b = c("x", "y")),
    ph_location_type("body")
  )
  m <- as.matrix(avec_tbl)
  expect_true(is.matrix(m))
  expect_equal(dim(m), c(3L, 2L))
  expect_equal(m[1, ], c("a", "b"))
})

test_that("rbind_match_columns() keeps the columns when nothing has rows", {
  vide <- data.frame(a = character(0), b = integer(0), stringsAsFactors = FALSE)
  plein <- data.frame(a = "x", b = 1L, stringsAsFactors = FALSE)

  r <- rbind_match_columns(list(vide, vide))
  expect_s3_class(r, "data.frame")
  expect_equal(nrow(r), 0L)
  expect_equal(names(r), c("a", "b"))

  # With no element at all there is no column name to read, so an empty frame
  # is the most that can be said -- still a data.frame, never NULL.
  expect_s3_class(rbind_match_columns(list()), "data.frame")

  # Stacking is unchanged.
  expect_equal(nrow(rbind_match_columns(list(vide, plein))), 1L)
  expect_equal(nrow(rbind_match_columns(list(plein, plein))), 2L)
})

# Shape before value: a scalar check reached with a vector ----

# A valid 1x1 PNG, written from its bytes. No graphics device is opened, so
# nothing is left broken for the tests that follow.
un_png_minuscule <- function() {
  octets <- as.raw(c(
    0x89,
    0x50,
    0x4e,
    0x47,
    0x0d,
    0x0a,
    0x1a,
    0x0a,
    0x00,
    0x00,
    0x00,
    0x0d,
    0x49,
    0x48,
    0x44,
    0x52,
    0x00,
    0x00,
    0x00,
    0x01,
    0x00,
    0x00,
    0x00,
    0x01,
    0x08,
    0x06,
    0x00,
    0x00,
    0x00,
    0x1f,
    0x15,
    0xc4,
    0x89,
    0x00,
    0x00,
    0x00,
    0x0a,
    0x49,
    0x44,
    0x41,
    0x54,
    0x78,
    0x9c,
    0x63,
    0x00,
    0x01,
    0x00,
    0x00,
    0x05,
    0x00,
    0x01,
    0x0d,
    0x0a,
    0x2d,
    0xb4,
    0x00,
    0x00,
    0x00,
    0x00,
    0x49,
    0x45,
    0x4e,
    0x44,
    0xae,
    0x42,
    0x60,
    0x82
  ))
  f <- tempfile(fileext = ".png")
  writeBin(octets, f)
  f
}

test_that("functions taking one path refuse a vector, saying what they expect", {
  # Written byte for byte rather than drawn: png() + plot.new() needs a device
  # large enough for default margins, and a small one leaves the device broken
  # for every later test ("figure margins too large").
  img <- un_png_minuscule()
  d <- read_docx()

  # body_add_img(): the `if (file_type %in% ".svg")` below used to run on a
  # file_type of length 2 or 0.
  expect_error(
    body_add_img(d, src = c(img, img), width = 1, height = 1),
    "Incorrect input for"
  )
  expect_error(
    body_add_img(d, src = character(0), width = 1, height = 1),
    "Incorrect input for"
  )
  expect_error(
    body_add_img(d, src = 42, width = 1, height = 1),
    "Expected a single string"
  )

  # body_add_docx(): same shape, on a grepl() inside an if.
  expect_error(
    body_add_docx(d, src = c("a.docx", "b.docx")),
    "Incorrect input for"
  )

  # unpack_folder(): checked before anything is read or written, as
  # pack_folder() already did.
  expect_error(unpack_folder(c("a", "b"), tempfile()), "Incorrect input for")
  expect_error(unpack_folder(character(0), tempfile()), "Incorrect input for")
  expect_error(unpack_folder(42, tempfile()), "Expected a single string")
  expect_error(unpack_folder(img, 42), "Incorrect input for `folder`")

  # read_docx() and read_pptx(), through stop_if_file_missing().
  expect_error(read_docx(c("a.docx", "b.docx")), "Incorrect input for `path`")
  expect_error(read_pptx(c("a.pptx", "b.pptx")), "Incorrect input for `path`")

  # And a single path still works, NULL included.
  expect_no_error(read_docx())
  expect_no_error(read_pptx())
  expect_no_error(body_add_img(d, src = img, width = 1, height = 1))
})

test_that("layout_default() takes one name, and still clears with NA", {
  x <- read_pptx()

  expect_error(layout_default(x, c("a", "b")), "Incorrect input for `layout`")
  expect_error(
    layout_default(x, "Title Slide", master = c("a", "b")),
    "Incorrect input for `master`"
  )

  # NA clears the default and NULL reads it: both documented, both still work.
  x <- layout_default(x, "Title Slide")
  expect_true(has_layout_default(x))
  x <- layout_default(x, NA)
  expect_false(has_layout_default(x))
  expect_type(layout_default(x, as_list = TRUE), "list")
})

test_that("an external_img holding several files says it cannot be placed", {
  img <- un_png_minuscule()

  # external_img() is vectorised on purpose, so it accepts them; nothing can
  # place them, and the message used to be "the condition has length > 1" from
  # inside a call the user never made.
  deux <- external_img(c(img, img))
  expect_s3_class(deux, "external_img")

  expect_error(
    ph_with(
      add_slide(read_pptx(), "Title and Content", "Office Theme"),
      deux,
      ph_location_type("body")
    ),
    "holds 2 files"
  )
  expect_error(
    body_add_fpar(read_docx(), fpar(deux)),
    "holds 2 files"
  )

  # One file still goes in, both ways.
  expect_no_error(ph_with(
    add_slide(read_pptx(), "Title and Content", "Office Theme"),
    external_img(img),
    ph_location_type("body")
  ))
  expect_no_error(body_add_fpar(read_docx(), fpar(external_img(img))))
})

# The sheet named by sheet_*() ----

test_that("a sheet is named by a single string", {
  x <- read_xlsx()
  df <- data.frame(a = 1)
  expect_error(
    sheet_write_data(x, df, sheet = character(0)),
    "Expected a single string but got 0 of them"
  )
  expect_error(
    sheet_select(x, sheet = c("Feuil1", "Feuil1")),
    "Expected a single string but got 2 of them"
  )
  expect_error(
    sheet_add_drawing(
      x,
      value = external_img(file.path(R.home("doc"), "html", "logo.jpg")),
      sheet = 1
    ),
    "Expected a single string but got a number"
  )
  err <- tryCatch(sheet_remove(x, sheet = "nope"), error = identity)
  expect_match(conditionMessage(err), "Sheet \"nope\" not found")
  expect_identical(as.character(err$call[[1]]), "sheet_remove")
})

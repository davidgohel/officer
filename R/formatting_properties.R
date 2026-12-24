# check properties helpers ----
#
# These ten both check a value and store it: `obj[[varname]] <- value` uses the
# name of the variable the caller passed, which is why substitute() is here and
# why they are not the stop_if_not_* family of utils.R, which stores nothing.
# Each call site must pass a bare name: an expression such as `x$color` gives
# c("$", "x", "color") and breaks the storage, not only the message.

# `is.na()` answers once per element, and `||` has wanted a length of 1 since
# R 4.3. So `is.na(x) || (... && length(x) == 1)` raises R's own error on a
# vector -- "'length = 2' in coercion to 'logical(1)'" -- before reaching the
# length test that is written right there. Asking for the length first costs
# one call, and keeps the refusal naming the argument and the function.
is_na_scalar <- function(x) {
  length(x) == 1 && is.na(x)
}

check_spread_integer <- function(obj, value, dest, call = parent.frame()) {
  varname <- as.character(substitute(value))
  if (is.numeric(value) && length(value) == 1 && value >= 0) {
    for (i in dest) {
      obj[[i]] <- as.integer(value)
    }
  } else if (length(value) == 1 && is.na(value)) {
    for (i in dest) {
      obj[[varname]] <- value
    }
  } else {
    stop_not_positive_scalar(varname, value, "integer", call = call)
  }
  obj
}

check_set_color <- function(obj, value, call = parent.frame()) {
  varname <- as.character(substitute(value))
  if (length(value) != 1 || (!is.color(value) && !is.na(value))) {
    stop_not_a_colour(varname, value, call = call)
  } else {
    obj[[varname]] <- value
  }
  obj
}


check_set_border <- function(obj, value, call = parent.frame()) {
  varname <- as.character(substitute(value))
  if (!inherits(value, "fp_border")) {
    stop_not_this_class(varname, value, "fp_border", call = call)
  } else {
    obj[[varname]] <- value
  }
  obj
}

check_spread_border <- function(obj, value, dest, call = parent.frame()) {
  varname <- as.character(substitute(value))
  if (!inherits(value, "fp_border")) {
    stop_not_this_class(varname, value, "fp_border", call = call)
  }
  for (i in dest) {
    obj[[i]] <- value
  }
  obj
}

check_set_integer <- function(obj, value, call = parent.frame()) {
  varname <- as.character(substitute(value))
  if (
    is_na_scalar(value) ||
      (is.numeric(value) && length(value) == 1 && value >= 0)
  ) {
    obj[[varname]] <- as.integer(value)
  } else {
    stop_not_positive_scalar(varname, value, "integer", call = call)
  }
  obj
}

check_set_numeric <- function(obj, value, call = parent.frame()) {
  varname <- as.character(substitute(value))
  if (
    is_na_scalar(value) ||
      (is.numeric(value) && length(value) == 1 && value >= 0)
  ) {
    obj[[varname]] <- as.double(value)
  } else {
    stop_not_positive_scalar(varname, value, "numeric", call = call)
  }
  obj
}


check_set_bool <- function(obj, value, call = parent.frame()) {
  varname <- as.character(substitute(value))
  if (is_na_scalar(value) || (is.logical(value) && length(value) == 1)) {
    obj[[varname]] <- value
  } else {
    stop_not_a_bool(varname, value, call = call)
  }
  obj
}
check_set_chr <- function(obj, value, call = parent.frame()) {
  varname <- as.character(substitute(value))
  if (is_na_scalar(value) || (is.character(value) && length(value) == 1)) {
    obj[[varname]] <- value
  } else {
    stop_not_a_string(varname, value, call = call)
  }
  obj
}

check_set_choice <- function(obj, value, choices, call = parent.frame()) {
  varname <- as.character(substitute(value))

  if (is_na_scalar(value)) {
    obj[[varname]] <- value
  } else {
    if (is.character(value) && length(value) == 1) {
      if (!value %in% choices) {
        cli::cli_abort(
          c(
            "Incorrect input for {.arg {varname}}",
            "x" = "{.val {value}} is not one of {.or {.val {choices}}}."
          ),
          call = call
        )
      }
      obj[[varname]] <- value
    } else {
      cli::cli_abort(
        c(
          "Incorrect input for {.arg {varname}}",
          "x" = "Expected a single string but got {.obj_type_friendly {value}}.",
          "i" = "One of {.or {.val {choices}}}."
        ),
        call = call
      )
    }
  }

  obj
}

check_set_class <- function(obj, value, cl, call = parent.frame()) {
  varname <- as.character(substitute(value))
  if (!inherits(value, cl)) {
    stop_not_this_class(varname, value, cl, call = call)
  } else {
    obj[[varname]] <- value
  }
  obj
}

# `what` is the maker to name as the way out: fp_border() for a border,
# sp_lineend() for a line end. A class with no maker of its own falls back to
# naming nothing, which is still better than the bare sentence.
stop_not_this_class <- function(varname, value, cl, call = parent.frame()) {
  maker <- switch(
    cl,
    fp_border = "{.fn officer::fp_border} makes one.",
    fp_tabs = "{.fn officer::fp_tabs} makes one, from {.fn officer::fp_tab} values.",
    sp_lineend = "{.fn officer::sp_lineend} makes one.",
    NULL
  )
  cli::cli_abort(
    c(
      "Incorrect input for {.arg {varname}}",
      "x" = "Expected {.cls {cl}} but got {.cls {class(value)[1]}}.",
      "i" = maker
    ),
    call = call
  )
}

stop_not_a_colour <- function(varname, value, call = parent.frame()) {
  cli::cli_abort(
    c(
      "Incorrect input for {.arg {varname}}",
      "x" = if (length(value) != 1) {
        "{.arg {varname}} holds {length(value)} values, and one is expected."
      } else {
        "{.val {value}} is not a colour."
      },
      "i" = "A name from {.fn grDevices::colors}, or {.val #RRGGBB}, or {.code NA} for none."
    ),
    call = call
  )
}

stop_not_a_bool <- function(varname, value, call = parent.frame()) {
  cli::cli_abort(
    c(
      "Incorrect input for {.arg {varname}}",
      "x" = if (length(value) != 1) {
        "{.arg {varname}} holds {length(value)} values, and one is expected."
      } else {
        "Expected {.code TRUE} or {.code FALSE} but got {.obj_type_friendly {value}}."
      }
    ),
    call = call
  )
}

stop_not_a_string <- function(varname, value, call = parent.frame()) {
  cli::cli_abort(
    c(
      "Incorrect input for {.arg {varname}}",
      "x" = if (length(value) != 1) {
        "{.arg {varname}} holds {length(value)} values, and one is expected."
      } else {
        "Expected a single string but got {.obj_type_friendly {value}}."
      }
    ),
    call = call
  )
}

stop_not_positive_scalar <- function(
  varname,
  value,
  kind,
  call = parent.frame()
) {
  reason <- if (is.numeric(value) && length(value) == 1) {
    "{.arg {varname}} is {.val {value}}, and it must be 0 or more."
  } else if (is.numeric(value)) {
    "{.arg {varname}} holds {length(value)} values, and one is expected."
  } else {
    "Expected a single {kind} of 0 or more but got {.obj_type_friendly {value}}."
  }
  cli::cli_abort(
    c(
      "Incorrect input for {.arg {varname}}",
      "x" = reason
    ),
    call = call
  )
}

default_rpr <- data.frame(
  stringsAsFactors = FALSE,
  font.size = NA_integer_,
  bold = as.logical(NA),
  italic = as.logical(NA),
  underlined = as.logical(NA),
  strike = as.logical(NA),
  hidden = as.logical(NA),
  color = NA_character_,
  font.family = NA_character_,
  bold.cs = as.logical(NA),
  font.size.cs = NA_integer_,
  vertical.align = NA_character_,
  shading.color = NA_character_,
  hansi.family = NA_character_,
  eastasia.family = NA_character_,
  cs.family = NA_character_,
  lang.val = NA_character_,
  lang.eastasia = NA_character_,
  lang.bidi = NA_character_
)

# The second family of this file: these four check without storing, and fp_text()
# alone uses them, through `if (is_bool(bold)) { ... }`. They are kept because
# that is what the twelve call sites expect, and they say the same thing as the
# storing family.
is_positive_numeric <- function(x, call = parent.frame()) {
  varname <- as.character(substitute(x))
  test <- is_na_scalar(x) || (is.numeric(x) && length(x) == 1 && x >= 0)
  if (!test) {
    stop_not_positive_scalar(varname, x, "numeric", call = call)
  }
  test
}
is_bool <- function(x, call = parent.frame()) {
  varname <- as.character(substitute(x))
  test <- is_na_scalar(x) || (is.logical(x) && length(x) == 1)
  if (!test) {
    stop_not_a_bool(varname, x, call = call)
  }
  test
}
is_color <- function(x, call = parent.frame()) {
  varname <- as.character(substitute(x))
  test <- is_na_scalar(x) || (length(x) == 1 && is.color(x))
  if (!test) {
    stop_not_a_colour(varname, x, call = call)
  }
  test
}
is_character <- function(x, call = parent.frame()) {
  varname <- as.character(substitute(x))
  test <- is_na_scalar(x) || (is.character(x) && length(x) == 1)
  if (!test) {
    stop_not_a_string(varname, x, call = call)
  }
  test
}
# fp_text ----
#' @title Text formatting properties
#' @description Create an `fp_text` object that describes
#' text formatting properties.
#'
#' @param color font color - a single character value specifying
#' a valid color (e.g. "#000000" or "black").
#' @param font.size font size (in point) - 0 or positive integer value.
#' @param bold is bold
#' @param italic is italic
#' @param underlined is underlined
#' @param strike is strikethrough
#' @param hidden is hidden. Hidden text keeps its other properties but is
#' neither displayed nor printed by 'Word' (unless the reader asks to show
#' hidden text); `\v` in RTF, `display:none` in HTML. 'PowerPoint' has no
#' hidden text: the property is ignored there. The paragraph mark of a
#' paragraph is hidden with the `fp_mark` argument of [fpar()].
#' @param font.family single character value. Specifies the font to
#' be used to format characters in the Unicode range (U+0000-U+007F).
#' @param cs.family optional font to be used to format
#' characters in a complex script Unicode range. For example, Arabic
#' text might be displayed using the "Arial Unicode MS" font.
#' @param eastasia.family optional font to be used to
#' format characters in an East Asian Unicode range. For example,
#' Japanese text might be displayed using the "MS Mincho" font.
#' @param hansi.family optional. Specifies the font to be used to format
#' characters in a Unicode range which does not fall into one of the
#' other categories.
#' @param vertical.align single character value specifying font vertical alignments.
#' Expected value is one of the following : default `'baseline'`
#' or `'subscript'` or `'superscript'`
#' @param shading.color shading color - a single character value specifying
#' a valid color (e.g. "#000000" or "black").
#' @return a `fp_text` object
#' @examples
#' fp_text()
#' fp_text(color = "red")
#' fp_text(bold = TRUE, shading.color = "yellow")
#' @family functions for defining formatting properties
#' @seealso [ftext()], [fpar()]
#' @export
fp_text <- function(
  color = "black",
  font.size = 10,
  bold = FALSE,
  italic = FALSE,
  underlined = FALSE,
  strike = FALSE,
  font.family = "Arial",
  cs.family = NULL,
  eastasia.family = NULL,
  hansi.family = NULL,
  vertical.align = "baseline",
  shading.color = "transparent",
  hidden = FALSE
) {
  out <- default_rpr
  if (is_positive_numeric(font.size)) {
    out$font.size <- font.size
    out$font.size.cs <- font.size
  }
  if (is_bool(bold)) {
    out$bold <- bold
    out$bold.cs <- bold
  }
  if (is_bool(italic)) {
    out$italic <- italic
  }
  if (is_bool(underlined)) {
    out$underlined <- underlined
  }
  if (is_bool(strike)) {
    out$strike <- strike
  }
  if (is_bool(hidden)) {
    out$hidden <- hidden
  }
  if (is_color(color)) {
    out$color <- color
  }
  if (is_character(font.family)) {
    out$font.family <- font.family
  }

  if (is.null(cs.family)) {
    cs.family <- font.family
  }
  if (is.null(eastasia.family)) {
    eastasia.family <- font.family
  }
  if (is.null(hansi.family)) {
    hansi.family <- font.family
  }
  if (is_character(cs.family)) {
    out$cs.family <- cs.family
  }
  if (is_character(eastasia.family)) {
    out$eastasia.family <- eastasia.family
  }
  if (is_character(hansi.family)) {
    out$hansi.family <- hansi.family
  }

  out <- check_set_choice(
    obj = out,
    value = vertical.align,
    choices = c("subscript", "superscript", "baseline")
  )
  out <- check_set_color(out, shading.color)

  class(out) <- "fp_text"

  out
}


#' @rdname fp_text
#' @description Function `fp_text_lite()` is generating properties
#' with only entries for the parameters users provided. The
#' undefined properties will inherit from the default settings.
#' @export
fp_text_lite <- function(
  color = NA,
  font.size = NA,
  font.family = NA,
  cs.family = NA,
  eastasia.family = NA,
  hansi.family = NA,
  bold = NA,
  italic = NA,
  underlined = NA,
  strike = NA,
  vertical.align = "baseline",
  shading.color = NA,
  hidden = NA
) {
  fp_text(
    color = color,
    font.size = font.size,
    bold = bold,
    italic = italic,
    underlined = underlined,
    strike = strike,
    font.family = font.family,
    cs.family = cs.family,
    eastasia.family = eastasia.family,
    hansi.family = hansi.family,
    vertical.align = vertical.align,
    shading.color = shading.color,
    hidden = hidden
  )
}

#' @rdname fp_text
#' @param format format type, wml for MS word, pml for
#' MS PowerPoint and html.
#' @param type output type - one of 'wml', 'pml', 'html', 'rtf'.
#' @export
format.fp_text <- function(x, type = "wml", ...) {
  if (!is_scalar_character(type) || !type %in% c("wml", "pml", "html", "rtf")) {
    cli::cli_abort(c(
      "Incorrect input for {.arg type}",
      "x" = "{.arg type} is one of {.or {.val {c('wml', 'pml', 'html', 'rtf')}}}, not {.val {type}}"
    ))
  }

  if (type == "wml") {
    rpr_wml(x)
  } else if (type == "pml") {
    rpr_pml(x)
  } else if (type == "html") {
    rpr_css(x)
  } else if (type == "rtf") {
    rpr_rtf(x)
  } else {
    # Unreachable: `type` is checked against these four at the top of the
    # function. It stays as a guard because a fifth format added to that check
    # and not here would otherwise fall through in silence.
    cli::cli_abort(c(
      "Internal error: no writer for {.val {type}}.",
      "i" = "This is a bug in officer; please report it at {.url https://github.com/davidgohel/officer/issues}."
    ))
  }
}

#' @export
to_wml.fp_text <- function(x, add_ns = FALSE, ...) {
  format(x, type = "wml")
}

#' @param x `fp_text` object
#' @examples
#' print(fp_text(color = "red", font.size = 12))
#' @rdname fp_text
#' @export
print.fp_text <- function(x, ...) {
  out <- data.frame(
    font.size = as.double(x$font.size),
    italic = x$italic,
    bold = x$bold,
    underlined = x$underlined,
    strike = x$strike,
    color = x$color,
    shading = x$shading.color,
    fontname = x$font.family,
    fontname_cs = x$cs.family,
    fontname_eastasia = x$eastasia.family,
    fontname.hansi = x$hansi.family,
    vertical_align = x$vertical.align,
    hidden = isTRUE(x$hidden),
    stringsAsFactors = FALSE
  )
  print(out)
  invisible()
}


#' @param object `fp_text` object to modify
#' @param ... further arguments - not used
#' @rdname fp_text
#' @export
update.fp_text <- function(
  object,
  color,
  font.size,
  bold,
  italic,
  underlined,
  strike,
  font.family,
  cs.family,
  eastasia.family,
  hansi.family,
  vertical.align,
  shading.color,
  hidden,
  ...
) {
  chkDots(...)
  if (!missing(font.size)) {
    object <- check_set_numeric(obj = object, font.size)
  }
  if (!missing(bold)) {
    object <- check_set_bool(obj = object, bold)
  }
  if (!missing(italic)) {
    object <- check_set_bool(obj = object, italic)
  }
  if (!missing(underlined)) {
    object <- check_set_bool(obj = object, underlined)
  }
  if (!missing(strike)) {
    object <- check_set_bool(obj = object, strike)
  }
  if (!missing(color)) {
    object <- check_set_color(object, color)
  }
  if (!missing(font.family)) {
    object <- check_set_chr(object, font.family)
  }
  if (!missing(cs.family)) {
    object <- check_set_chr(object, cs.family)
  }
  if (!missing(eastasia.family)) {
    object <- check_set_chr(object, eastasia.family)
  }
  if (!missing(hansi.family)) {
    object <- check_set_chr(object, hansi.family)
  }
  if (!missing(vertical.align)) {
    object <- check_set_choice(
      obj = object,
      value = vertical.align,
      choices = c("subscript", "superscript", "baseline")
    )
  }
  if (!missing(shading.color)) {
    object <- check_set_color(object, shading.color)
  }
  if (!missing(hidden)) {
    object <- check_set_bool(obj = object, hidden)
  }

  object
}

# fp_border ----
border_styles <- c(
  "nil",
  "none",
  "solid",
  "single",
  "thick",
  "double",
  "dotted",
  "dashed",
  "dotDash",
  "dotDotDash",
  "triple",
  "thinThickSmallGap",
  "thickThinSmallGap",
  "thinThickThinSmallGap",
  "thinThickMediumGap",
  "thickThinMediumGap",
  "thinThickThinMediumGap",
  "thinThickLargeGap",
  "thickThinLargeGap",
  "thinThickThinLargeGap",
  "wave",
  "doubleWave",
  "dashSmallGap",
  "dashDotStroked",
  "threeDEmboss",
  "ridge",
  "threeDEngrave",
  "groove",
  "outset",
  "inset"
)

#' @title Border properties object
#'
#' @description create a border properties object.
#'
#' @param color border color - single character value (e.g. "#000000" or "black")
#' @param style border style - single character value : See Details for supported
#'  border styles.
#' @param width border width - an integer value : 0>= value
#' @details For Word output the following border styles are supported:
#'
#' * "none" or "nil" - No Border
#' * "solid" or "single" - Single Line Border
#' * "thick" - Single Line Border
#' * "double" - Double Line Border
#' * "dotted" - Dotted Line Border
#' * "dashed" - Dashed Line Border
#' * "dotDash" - Dot Dash Line Border
#' * "dotDotDash" - Dot Dot Dash Line Border
#' * "triple" - Triple Line Border
#' * "thinThickSmallGap" - Thin, Thick Line Border
#' * "thickThinSmallGap" - Thick, Thin Line Border
#' * "thinThickThinSmallGap" - Thin, Thick, Thin Line Border
#' * "thinThickMediumGap" - Thin, Thick Line Border
#' * "thickThinMediumGap" - Thick, Thin Line Border
#' * "thinThickThinMediumGap" - Thin, Thick, Thin Line Border
#' * "thinThickLargeGap" - Thin, Thick Line Border
#' * "thickThinLargeGap" - Thick, Thin Line Border
#' * "thinThickThinLargeGap" - Thin, Thick, Thin Line Border
#' * "wave" - Wavy Line Border
#' * "doubleWave" - Double Wave Line Border
#' * "dashSmallGap" - Dashed Line Border
#' * "dashDotStroked" - Dash Dot Strokes Line Border
#' * "threeDEmboss" or "ridge" - 3D Embossed Line Border
#' * "threeDEngrave" or "groove" - 3D Engraved Line Border
#' * "outset" - Outset Line Border
#' * "inset" - Inset Line Border
#'
#' For HTML output only a limited amount of border styles are supported:
#'
#' * "none" or "nil" - No Border
#' * "solid" or "single" - Single Line Border
#' * "double" - Double Line Border
#' * "dotted" - Dotted Line Border
#' * "dashed" - Dashed Line Border
#' * "threeDEmboss" or "ridge" - 3D Embossed Line Border
#' * "threeDEngrave" or "groove" - 3D Engraved Line Border
#' * "outset" - Outset Line Border
#' * "inset" - Inset Line Border
#'
#' Non-supported Word border styles will default to "solid".
#' @examples
#' fp_border()
#' fp_border(color = "orange", style = "solid", width = 1)
#' fp_border(color = "gray", style = "dotted", width = 1)
#' @export
#' @family functions for defining formatting properties
fp_border <- function(color = "black", style = "solid", width = 1) {
  out <- list()
  out <- check_set_numeric(obj = out, width)
  out <- check_set_color(out, color)
  out <- check_set_choice(
    obj = out,
    style,
    choices = border_styles
  )

  class(out) <- "fp_border"
  out
}

#' @param object fp_border object
#' @param ... further arguments - not used
#' @rdname fp_border
#' @examples
#'
#' # modify object ------
#' border <- fp_border()
#' update(border, style = "dotted", width = 3)
#' @export
update.fp_border <- function(object, color, style, width, ...) {
  chkDots(...)
  if (!missing(color)) {
    object <- check_set_color(object, color)
  }

  if (!missing(width)) {
    object <- check_set_numeric(obj = object, width)
  }

  if (!missing(style)) {
    object <- check_set_choice(obj = object, style, choices = border_styles)
  }

  object
}

#' @export
print.fp_border <- function(x, ...) {
  msg <- paste0(
    "line: color: ",
    x$color,
    ", width: ",
    x$width,
    ", style: ",
    x$style,
    "\n"
  )
  cat(msg)
  invisible()
}

# tabs ----
#' @export
#' @title Tabulation mark properties object
#'
#' @description create a tabulation mark properties setting object for Word
#' or RTF. Results can be used as arguments of [fp_tabs()].
#'
#' Once tabulation marks settings are defined, tabulation marks can
#' be added with [run_tab()] inside a call to [fpar()] or
#' with `\t` within 'flextable' content.
#'
#' Decimal tabs follow a particular rule in table cells, see [fp_tabs()].
#'
#' @param pos position of the tab stop, in inches, measured from the left
#' edge of the text: the left margin of the page in 'Word', the inside of the
#' text box on a slide, the left border of a table cell. The indentation of the
#' paragraph does not move it. A decimal tab puts the decimal mark there.
#' @param style style of the tab. Possible values are:
#' "decimal", "left", "right" or "center".
#' @examples
#' fp_tab(pos = 0.4, style = "decimal")
#' fp_tab(pos = 1, style = "right")
#' @family functions for defining formatting properties
fp_tab <- function(pos, style = "decimal") {
  out <- list()
  out <- check_set_numeric(obj = out, pos)
  out <- check_set_choice(
    obj = out,
    style,
    choices = c(
      "decimal",
      "left",
      "right",
      "center"
    )
  )

  class(out) <- "fp_tab"
  out
}

#' @export
to_wml.fp_tab <- function(x, add_ns = FALSE, ...) {
  sprintf(
    "<w:tab w:val=\"%s\" w:leader=\"none\" w:pos=\"%.0f\"/>",
    x$style,
    inch_to_tweep(x$pos)
  )
}
#' @export
as.character.fp_tab <- function(x, ...) {
  paste(x$style, x$pos, sep = "_")
}


#' @export
#' @title Tabs properties object
#'
#' @description create a set of tabulation mark properties object for Word,
#' RTF or PowerPoint. Results can be used as arguments `tabs` of [fp_par()]
#' and will only have effects in Word, RTF or PowerPoint outputs. A workbook
#' has none: in a cell of 'Excel', a tab is kept as a character and is not
#' shown.
#'
#' Once a set of tabulation marks settings is defined, tabulation marks can
#' be added with [run_tab()] inside a call to [fpar()] or
#' with `\t` within 'flextable' content.
#'
#' @section Decimal tabs in a table cell:
#' 'Word' does not treat a decimal tab the same way in a table cell and in a
#' paragraph of the body. To align numbers on their decimal mark in the cells
#' of a table:
#'
#' - if the decimal tab is the only tab of the cell, do not add a tabulation
#' mark: 'Word' aligns the number by itself. With a tabulation mark before it,
#' the number is no longer aligned.
#' - if the cell has several tabs, add one tabulation mark per tab, as in a
#' paragraph: `"\t12.5\t(3.25)"` for two decimal tabs.
#'
#' 'PowerPoint' always needs the tabulation mark, in a table cell as in a
#' paragraph: a number without one is not aligned. With a single decimal tab,
#' the same content cannot be right in both 'Word' and 'PowerPoint'.
#'
#' In all cases the paragraph must be left aligned. This matters for a
#' 'flextable', where numeric columns are right aligned by default.
#'
#' In a paragraph of the body, a tabulation mark is always needed.
#' @param ... [fp_tab] objects
#' @examples
#' z <- fp_tabs(
#'   fp_tab(pos = 0.4, style = "decimal"),
#'   fp_tab(pos = 1, style = "decimal")
#' )
#' fpar(
#'   run_tab(), ftext("88."),
#'   run_tab(), ftext("987.45"),
#'   fp_p = fp_par(
#'     tabs = z
#'   )
#' )
#' @family functions for defining formatting properties
fp_tabs <- function(...) {
  out <- list(...)
  if (length(out) > 0) {
    are_fp_tab <- sapply(out, inherits, "fp_tab")
    if (!all(are_fp_tab)) {
      cli::cli_abort(c(
        "Incorrect input for {.fn officer::fp_tabs}",
        "x" = "{cli::qty(sum(!are_fp_tab))}Argument{?s} {.val {which(!are_fp_tab)}} {cli::qty(sum(!are_fp_tab))}{?is/are} not {.cls fp_tab}.",
        "i" = "{.fn officer::fp_tab} makes one, from a position and a kind."
      ))
    }
  }

  class(out) <- "fp_tabs"
  out
}

#' @export
to_wml.fp_tabs <- function(x, add_ns = FALSE, ...) {
  if (length(x) > 0) {
    paste0("<w:tabs>", do.call(paste0, lapply(x, to_wml)), "</w:tabs>")
  } else {
    ""
  }
}

#' @export
as.character.fp_tabs <- function(x, ...) {
  if (length(x) > 0) {
    z <- lapply(x, as.character)
    z$sep <- "&"
    do.call(paste, z)
  } else {
    NA_character_
  }
}

# fp_par -----
#' @title Paragraph formatting properties
#'
#' @description Create a `fp_par` object that describes
#' paragraph formatting properties.
#'
#' @param text.align text alignment - a single character value, expected value
#' is one of 'left', 'right', 'center', 'justify'.
#' @param padding.bottom,padding.top,padding.left,padding.right paragraph paddings - 0 or positive integer value.
#' @param padding paragraph paddings - 0 or positive integer value. Argument `padding` overwrites
#' arguments `padding.bottom`, `padding.top`, `padding.left`, `padding.right`.
#' @param line_spacing line spacing, 1 is single line spacing, 2 is double line spacing.
#' @param border shortcut for all borders.
#' @param border.bottom,border.left,border.top,border.right [fp_border()] for
#' borders. overwrite other border properties.
#' @param shading.color shading color - a single character value specifying
#' a valid color (e.g. "#000000" or "black").
#' @param keep_with_next a scalar logical. Specifies that the paragraph (or at least part of it) should be rendered
#' on the same page as the next paragraph when possible.
#' @param page_break_before a scalar logical. Specifies that the paragraph
#' starts a new page ('Word' option "Page break before"). Unlike a page break
#' added with [run_pagebreak()], it takes no room and is not lost at the top
#' of the next page; it also works on the first paragraph of a table, where
#' 'Word' ignores a page break. `\pagebb` in RTF, `break-before:page` in
#' HTML; ignored in 'PowerPoint'.
#' @param tabs NULL (default) for no tabulation marks setting
#' or an object returned by [fp_tabs()]. Note this can only have effect with Word
#' or RTF outputs.
#' @param first_line first-line indent in points (positive moves the
#' first line to the right). `NA` (default) leaves the first-line indent
#' unset. Mutually exclusive with `hanging` -- if both are provided,
#' `hanging` wins.
#' @param hanging hanging indent in points (positive moves the first
#' line to the left relative to the following lines). `NA` (default)
#' leaves the hanging indent unset.
#' @param word_style Word paragraph style name
#' @return a `fp_par` object
#' @examples
#' fp_par(text.align = "center", padding = 5)
#' fp_par(padding.left = 40, hanging = 20)
#' @export
#' @family functions for defining formatting properties
#' @seealso [fpar]
fp_par <- function(
  text.align = "left",
  padding = 0,
  line_spacing = 1,
  border = fp_border(width = 0),
  padding.bottom,
  padding.top,
  padding.left,
  padding.right,
  border.bottom,
  border.left,
  border.top,
  border.right,
  shading.color = "transparent",
  keep_with_next = FALSE,
  tabs = NULL,
  first_line = NA,
  hanging = NA,
  word_style = "Normal",
  page_break_before = FALSE
) {
  out <- list()

  out <- check_set_color(out, shading.color)
  out <- check_set_choice(
    obj = out,
    value = text.align,
    choices = c("left", "right", "center", "justify")
  )
  # padding checking
  out <- check_spread_integer(
    out,
    padding,
    c(
      "padding.bottom",
      "padding.top",
      "padding.left",
      "padding.right"
    )
  )
  if (!missing(padding.bottom)) {
    out <- check_set_numeric(obj = out, padding.bottom)
  }
  if (!missing(padding.left)) {
    out <- check_set_numeric(obj = out, padding.left)
  }
  if (!missing(padding.top)) {
    out <- check_set_numeric(obj = out, padding.top)
  }
  if (!missing(padding.right)) {
    out <- check_set_numeric(obj = out, padding.right)
  }

  out <- check_set_numeric(obj = out, line_spacing)

  # border checking
  if (!is.null(border) && !isFALSE(border)) {
    out <- check_spread_border(
      obj = out,
      border,
      dest = c(
        "border.bottom",
        "border.top",
        "border.left",
        "border.right"
      )
    )
  }

  if (!missing(border.top) && !isFALSE(border.top)) {
    out <- check_set_border(obj = out, border.top)
  }
  if (!missing(border.bottom) && !isFALSE(border.bottom)) {
    out <- check_set_border(obj = out, border.bottom)
  }
  if (!missing(border.left) && !isFALSE(border.left)) {
    out <- check_set_border(obj = out, border.left)
  }
  if (!missing(border.right) && !isFALSE(border.right)) {
    out <- check_set_border(obj = out, border.right)
  }

  if (!is.null(tabs)) {
    out <- check_set_class(obj = out, value = tabs, cl = "fp_tabs")
  }

  out <- check_set_chr(obj = out, word_style)

  out$first_line <- validate_indent(first_line, "first_line")
  out$hanging <- validate_indent(hanging, "hanging")

  out <- check_set_bool(out, keep_with_next)
  out <- check_set_bool(out, page_break_before)
  class(out) <- "fp_par"

  out
}

validate_indent <- function(value, name) {
  if (is.null(value) || (length(value) == 1 && is.na(value))) {
    return(NA_real_)
  }
  if (!is.numeric(value) || length(value) != 1) {
    cli::cli_abort(c(
      "Incorrect input for {.arg {name}}",
      "x" = if (!is.numeric(value)) {
        "Expected a number but got {.obj_type_friendly {value}}."
      } else {
        "{.arg {name}} holds {length(value)} values, and one is expected."
      },
      "i" = "An indent is a number of points, or {.code NA} for none."
    ))
  }
  as.numeric(value)
}


#' @rdname fp_par
#' @description Function `fp_par_lite()` is generating properties
#' with only entries for the parameters users provided. The
#' undefined properties will inherit from the default settings.
#' @export
fp_par_lite <- function(
  text.align = NA,
  padding = NA,
  line_spacing = NA,
  border = FALSE,
  padding.bottom = NA,
  padding.top = NA,
  padding.left = NA,
  padding.right = NA,
  border.bottom = FALSE,
  border.left = FALSE,
  border.top = FALSE,
  border.right = FALSE,
  shading.color = NA,
  keep_with_next = NA,
  tabs = FALSE,
  first_line = NA,
  hanging = NA,
  word_style = NA,
  page_break_before = NA
) {
  if (isFALSE(tabs)) {
    tabs <- NULL
  }
  fp_par(
    text.align = text.align,
    padding = padding,
    line_spacing = line_spacing,
    border = border,
    padding.bottom = padding.bottom,
    padding.top = padding.top,
    padding.left = padding.left,
    padding.right = padding.right,
    border.bottom = border.bottom,
    border.left = border.left,
    border.top = border.top,
    border.right = border.right,
    shading.color = shading.color,
    keep_with_next = keep_with_next,
    tabs = tabs,
    first_line = first_line,
    hanging = hanging,
    word_style = word_style,
    page_break_before = page_break_before
  )
}


#' @export
#' @importFrom grDevices col2rgb
format.fp_par <- function(x, type = "wml", ...) {
  if (!is_scalar_character(type) || !type %in% c("wml", "pml", "html", "rtf")) {
    cli::cli_abort(c(
      "Incorrect input for {.arg type}",
      "x" = "{.arg type} is one of {.or {.val {c('wml', 'pml', 'html', 'rtf')}}}, not {.val {type}}"
    ))
  }

  if (type == "wml") {
    ppr_wml(x)
  } else if (type == "pml") {
    ppr_pml(x)
  } else if (type == "html") {
    ppr_css(x)
  } else if (type == "rtf") {
    ppr_rtf(x)
  } else {
    # Unreachable: `type` is checked against these four at the top of the
    # function. It stays as a guard because a fifth format added to that check
    # and not here would otherwise fall through in silence.
    cli::cli_abort(c(
      "Internal error: no writer for {.val {type}}.",
      "i" = "This is a bug in officer; please report it at {.url https://github.com/davidgohel/officer/issues}."
    ))
  }
}
#' @export
to_wml.fp_par <- function(x, add_ns = FALSE, ...) {
  format(x, type = "wml")
}

#' @param x,object `fp_par` object
#' @param ... further arguments - not used
#' @rdname fp_par
#' @export
print.fp_par <- function(x, ...) {
  out <- data.frame(
    text.align = as.character(x$text.align),
    padding.top = as.character(x$padding.top),
    padding.bottom = as.character(x$padding.bottom),
    padding.left = as.character(x$padding.left),
    padding.right = as.character(x$padding.right),
    shading.color = as.character(x$shading.color)
  )
  out <- as.data.frame(t(out))
  names(out) <- "values"
  print(out)
  if (
    !is.null(x$border.top) &&
      !isFALSE(x$border.top) &&
      !is.null(x$border.bottom) &&
      !isFALSE(x$border.bottom) &&
      !is.null(x$border.left) &&
      !isFALSE(x$border.left) &&
      !is.null(x$border.right) &&
      !isFALSE(x$border.right)
  ) {
    cat("borders:\n")
    borders <- rbind(
      as.data.frame(unclass(x$border.top)),
      as.data.frame(unclass(x$border.bottom)),
      as.data.frame(unclass(x$border.left)),
      as.data.frame(unclass(x$border.right))
    )
    row.names(borders) <- c("top", "bottom", "left", "right")
    print(borders)
  } else {
    cat("no borders!\n")
  }
}


#' @rdname fp_par
#' @examples
#' obj <- fp_par(text.align = "center", padding = 1)
#' update(obj, padding.bottom = 5)
#' @export
update.fp_par <- function(
  object,
  text.align,
  padding,
  border,
  padding.bottom,
  padding.top,
  padding.left,
  padding.right,
  border.bottom,
  border.left,
  border.top,
  border.right,
  shading.color,
  keep_with_next,
  first_line,
  hanging,
  word_style,
  page_break_before,
  line_spacing,
  tabs,
  ...
) {
  chkDots(...)
  if (!missing(text.align)) {
    object <- check_set_choice(
      obj = object,
      value = text.align,
      choices = c("left", "right", "center", "justify")
    )
  }
  if (!missing(word_style)) {
    object <- check_set_chr(obj = object, word_style)
  }

  # padding checking
  if (!missing(padding)) {
    object <- check_spread_integer(
      object,
      padding,
      c(
        "padding.bottom",
        "padding.top",
        "padding.left",
        "padding.right"
      )
    )
  }
  if (!missing(padding.bottom)) {
    object <- check_set_integer(obj = object, padding.bottom)
  }
  if (!missing(padding.left)) {
    object <- check_set_integer(obj = object, padding.left)
  }
  if (!missing(padding.top)) {
    object <- check_set_integer(obj = object, padding.top)
  }
  if (!missing(padding.right)) {
    object <- check_set_integer(obj = object, padding.right)
  }

  # border checking
  if (!missing(border)) {
    object <- check_spread_border(
      obj = object,
      border,
      dest = c(
        "border.bottom",
        "border.top",
        "border.left",
        "border.right"
      )
    )
  }
  if (!missing(border.top)) {
    object <- check_set_border(obj = object, border.top)
  }
  if (!missing(border.bottom)) {
    object <- check_set_border(obj = object, border.bottom)
  }
  if (!missing(border.left)) {
    object <- check_set_border(obj = object, border.left)
  }
  if (!missing(border.right)) {
    object <- check_set_border(obj = object, border.right)
  }

  if (!missing(shading.color)) {
    object <- check_set_color(object, shading.color)
  }
  if (!missing(keep_with_next)) {
    object <- check_set_bool(object, keep_with_next)
  }
  if (!missing(first_line)) {
    object$first_line <- validate_indent(first_line, "first_line")
  }
  if (!missing(hanging)) {
    object$hanging <- validate_indent(hanging, "hanging")
  }
  if (!missing(page_break_before)) {
    object <- check_set_bool(object, page_break_before)
  }
  if (!missing(line_spacing)) {
    object <- check_set_numeric(obj = object, line_spacing)
  }
  if (!missing(tabs)) {
    object <- check_set_class(obj = object, value = tabs, cl = "fp_tabs")
  }

  object
}

# fp_cell ----

vertical.align.styles <- c("top", "center", "bottom")
text.directions <- c("lrtb", "tbrl", "btlr")

#' @title Cell formatting properties
#'
#' @description Create a `fp_cell` object that describes cell formatting properties.
#'
#' @param border shortcut for all borders.
#' @param border.bottom,border.left,border.top,border.right [fp_border()] for borders.
#' @param vertical.align cell content vertical alignment - a single character value,
#' expected value is one of "center" or "top" or "bottom"
#' @param margin shortcut for all margins.
#' @param margin.bottom,margin.top,margin.left,margin.right cell margins - 0 or positive integer value.
#' @param background.color cell background color - a single character value specifying a
#' valid color (e.g. "#000000" or "black").
#' @param text.direction cell text rotation - a single character value, expected
#' value is one of "lrtb", "tbrl", "btlr".
#' @param rowspan specify how many rows the cell is spanned over
#' @param colspan specify how many columns the cell is spanned over
#' @export
#' @family functions for defining formatting properties
fp_cell <- function(
  border = fp_border(width = 0),
  border.bottom,
  border.left,
  border.top,
  border.right,
  vertical.align = "center",
  margin = 0,
  margin.bottom,
  margin.top,
  margin.left,
  margin.right,
  background.color = "transparent",
  text.direction = "lrtb",
  rowspan = 1,
  colspan = 1
) {
  out <- list()

  # border checking
  out <- check_spread_border(
    obj = out,
    border,
    dest = c(
      "border.bottom",
      "border.top",
      "border.left",
      "border.right"
    )
  )
  if (!missing(border.top)) {
    out <- check_set_border(obj = out, border.top)
  }
  if (!missing(border.bottom)) {
    out <- check_set_border(obj = out, border.bottom)
  }
  if (!missing(border.left)) {
    out <- check_set_border(obj = out, border.left)
  }
  if (!missing(border.right)) {
    out <- check_set_border(obj = out, border.right)
  }

  # background-color checking
  out <- check_set_color(out, background.color)

  out <- check_set_choice(
    obj = out,
    value = vertical.align,
    choices = vertical.align.styles
  )
  out <- check_set_choice(
    obj = out,
    value = text.direction,
    choices = text.directions
  )

  # margin checking
  out <- check_spread_integer(
    out,
    margin,
    c(
      "margin.bottom",
      "margin.top",
      "margin.left",
      "margin.right"
    )
  )

  if (!missing(margin.bottom)) {
    out <- check_set_integer(obj = out, margin.bottom)
  }
  if (!missing(margin.left)) {
    out <- check_set_integer(obj = out, margin.left)
  }
  if (!missing(margin.top)) {
    out <- check_set_integer(obj = out, margin.top)
  }
  if (!missing(margin.right)) {
    out <- check_set_integer(obj = out, margin.right)
  }

  out <- check_set_integer(obj = out, rowspan)
  out <- check_set_integer(obj = out, colspan)

  class(out) <- "fp_cell"
  out
}

#' @export
#' @title Cell formatting properties that set only what they are given
#' @description Create a [fp_cell()] object where nothing is set by default:
#' what is not given is left as it was. Used in `flextable::style()`, it
#' changes only the properties given, where [fp_cell()] also resets the others
#' to its defaults.
#' @inheritParams fp_cell
#' @family functions for defining formatting properties
#' @seealso [fp_text_lite()], [fp_par_lite()]
#' @examples
#' fp_cell_lite(background.color = "yellow")
fp_cell_lite <- function(
  border = NULL,
  border.bottom = NULL,
  border.left = NULL,
  border.top = NULL,
  border.right = NULL,
  vertical.align = NA,
  margin = NA,
  margin.bottom = NA,
  margin.top = NA,
  margin.left = NA,
  margin.right = NA,
  background.color = NA,
  text.direction = NA
) {
  out <- list()
  given <- list(
    bottom = border.bottom,
    top = border.top,
    left = border.left,
    right = border.right
  )
  for (side in names(given)) {
    b <- given[[side]] %||% border
    stop_if_not_class(b, "fp_border", arg = paste0("border.", side), null_ok = TRUE)
    out[paste0("border.", side)] <- list(b)
  }
  out <- check_set_choice(out, vertical.align, choices = vertical.align.styles)
  out <- check_set_choice(out, text.direction, choices = text.directions)
  out <- check_set_color(out, background.color)
  margins <- list(
    margin.bottom = margin.bottom,
    margin.top = margin.top,
    margin.left = margin.left,
    margin.right = margin.right
  )
  for (name in names(margins)) {
    m <- margins[[name]]
    if (is_na_scalar(m)) m <- margin
    if (!is_na_scalar(m) && !(is.numeric(m) && length(m) == 1 && m >= 0)) {
      stop_not_positive_scalar(name, m, "integer")
    }
    out[[name]] <- as.integer(m)
  }
  out$rowspan <- 1L
  out$colspan <- 1L
  class(out) <- "fp_cell"
  out
}


#' @export
#' @rdname fp_cell
#' @param x,object `fp_cell` object
#' @param type output type - one of 'wml', 'pml', 'html', 'rtf'.
#' @param ... further arguments - not used
format.fp_cell <- function(x, type = "wml", ...) {
  if (!is_scalar_character(type) || !type %in% c("wml", "pml", "html", "rtf")) {
    cli::cli_abort(c(
      "Incorrect input for {.arg type}",
      "x" = "{.arg type} is one of {.or {.val {c('wml', 'pml', 'html', 'rtf')}}}, not {.val {type}}"
    ))
  }

  if (type == "wml") {
    tcpr_wml(x)
  } else if (type == "pml") {
    tcpr_pml(x)
  } else if (type == "html") {
    tcpr_css(x)
  } else if (type == "rtf") {
    tcpr_rtf(x)
  } else {
    # Unreachable: `type` is checked against these four at the top of the
    # function. It stays as a guard because a fifth format added to that check
    # and not here would otherwise fall through in silence.
    cli::cli_abort(c(
      "Internal error: no writer for {.val {type}}.",
      "i" = "This is a bug in officer; please report it at {.url https://github.com/davidgohel/officer/issues}."
    ))
  }
}

#' @export
to_wml.fp_cell <- function(x, add_ns = FALSE, ...) {
  format(x, type = "wml")
}

#' @export
#' @rdname fp_cell
print.fp_cell <- function(x, ...) {
  cat(format(x, type = "html"))
}


#' @rdname fp_cell
#' @examples
#' obj <- fp_cell(margin = 1)
#' update(obj, margin.bottom = 5)
#' @export
update.fp_cell <- function(
  object,
  border,
  border.bottom,
  border.left,
  border.top,
  border.right,
  vertical.align,
  margin = 0,
  margin.bottom,
  margin.top,
  margin.left,
  margin.right,
  background.color,
  text.direction,
  rowspan = 1,
  colspan = 1,
  ...
) {
  chkDots(...)
  if (!missing(border)) {
    object <- check_spread_border(
      obj = object,
      border,
      dest = c(
        "border.bottom",
        "border.top",
        "border.left",
        "border.right"
      )
    )
  }
  if (!missing(border.top)) {
    object <- check_set_border(obj = object, border.top)
  }
  if (!missing(border.bottom)) {
    object <- check_set_border(obj = object, border.bottom)
  }
  if (!missing(border.left)) {
    object <- check_set_border(obj = object, border.left)
  }
  if (!missing(border.right)) {
    object <- check_set_border(obj = object, border.right)
  }

  # background-color checking
  if (!missing(background.color)) {
    object <- check_set_color(object, background.color)
  }

  if (!missing(vertical.align)) {
    object <- check_set_choice(
      obj = object,
      value = vertical.align,
      choices = vertical.align.styles
    )
  }
  if (!missing(text.direction)) {
    object <- check_set_choice(
      obj = object,
      value = text.direction,
      choices = text.directions
    )
  }

  # margin checking
  if (!missing(margin)) {
    object <- check_spread_integer(
      object,
      margin,
      c(
        "margin.bottom",
        "margin.top",
        "margin.left",
        "margin.right"
      )
    )
  }

  if (!missing(margin.bottom)) {
    object <- check_set_integer(obj = object, margin.bottom)
  }
  if (!missing(margin.left)) {
    object <- check_set_integer(obj = object, margin.left)
  }
  if (!missing(margin.top)) {
    object <- check_set_integer(obj = object, margin.top)
  }
  if (!missing(margin.right)) {
    object <- check_set_integer(obj = object, margin.right)
  }

  if (!missing(rowspan)) {
    object <- check_set_integer(obj = object, rowspan)
  }
  if (!missing(colspan)) {
    object <- check_set_integer(obj = object, colspan)
  }

  object
}

warn_left_out <- function(message, .envir = parent.frame(), class = NULL) {
  if (isFALSE(getOption("officer.left_out_warnings", TRUE))) {
    return(invisible())
  }
  cli::cli_warn(
    c(
      message,
      "i" = "Silence with {.code options(officer.left_out_warnings = FALSE)}."
    ),
    class = c(class, "officer_left_out"),
    .envir = .envir
  )
}

colours_of <- function(x) {
  if (is.null(x)) {
    return(character(0))
  }
  if (inherits(x, "block_list")) {
    is_par <- vapply(x, inherits, NA, what = "fpar")
    props <- c(
      lapply(x[is_par], `[[`, "fp_p"),
      lapply(x[is_par], `[[`, "fp_t"),
      unlist(lapply(x[is_par], function(p) {
        lapply(p$chunks, function(chunk) if (is.list(chunk)) chunk$pr)
      }), recursive = FALSE),
      unclass(x)[!is_par]
    )
    return(unlist(lapply(unique(props), colours_of), use.names = FALSE))
  }
  if (inherits(x, "fpar")) {
    return(c(
      colours_of(x$fp_p),
      colours_of(x$fp_t),
      unlist(
        lapply(x$chunks, function(chunk) if (is.list(chunk)) colours_of(chunk$pr)),
        use.names = FALSE
      )
    ))
  }
  if (inherits(x, c("fp_text", "fp_par", "fp_cell"))) {
    out <- unlist(x[intersect(names(x), c("color", "shading.color", "background.color"))], use.names = FALSE)
    borders <- x[grepl("^border", names(x))]
    borders <- Filter(function(b) inherits(b, "fp_border"), borders)
    return(c(out, unlist(lapply(borders, function(b) b$color), use.names = FALSE)))
  }
  character(0)
}

warn_transparency_left_out <- function(where, ...) {
  colours <- unique(unlist(lapply(list(...), colours_of), use.names = FALSE))
  colours <- colours[!is.na(colours) & !colours %in% "transparent"]
  if (!length(colours)) {
    return(invisible())
  }
  alpha <- grDevices::col2rgb(colours, alpha = TRUE)[4, ]
  partial <- sum(alpha > 0 & alpha < 255)
  if (partial < 1) {
    return(invisible())
  }
  noun <- if (partial > 1) "colours" else "colour"
  warn_left_out(
    "Left out of {where}: transparency ({partial} {noun}, written opaque), which {where} has no place for.",
    class = "officer_left_out_style"
  )
}

warn_text_background_left_out <- function(where, value) {
  runs <- if (inherits(value, "block_list")) {
    unlist(lapply(value, function(p) if (inherits(p, "fpar")) p$chunks), recursive = FALSE)
  } else if (inherits(value, "fpar")) {
    value$chunks
  }
  shading <- unlist(
    lapply(runs, function(chunk) if (is.list(chunk)) chunk$pr$shading.color),
    use.names = FALSE
  )
  shading <- shading[!is.na(shading) & !shading %in% "transparent"]
  n <- sum(grDevices::col2rgb(shading, alpha = TRUE)[4, ] > 0)
  if (n < 1) {
    return(invisible())
  }
  warn_left_out(
    "Left out of {where}: text background ({n}), which {where} has no place for.",
    class = "officer_left_out_style"
  )
}

word_runs_left_out <- c(
  run_comment = "comment",
  run_footnote = "footnote",
  run_word_field = "field",
  run_autonum = "automatic number",
  run_reference = "cross-reference"
)

warn_word_runs_left_out <- function(where, value) {
  runs_of <- function(chunks) {
    unlist(lapply(chunks, function(chunk) {
      if (inherits(chunk, c("run_bookmark", "run_comment"))) {
        c(list(chunk), runs_of(chunk$run))
      } else {
        list(chunk)
      }
    }), recursive = FALSE)
  }
  pars <- if (inherits(value, "fpar")) list(value) else value
  runs <- runs_of(unlist(lapply(pars, function(p) if (inherits(p, "fpar")) p$chunks), recursive = FALSE))
  kinds <- vapply(runs, function(r) {
    if (inherits(r, "hyperlink_ftext") && startsWith(r$href, "#")) {
      return("link to a bookmark")
    }
    hit <- intersect(class(r), names(word_runs_left_out))
    if (length(hit)) word_runs_left_out[[hit[1]]] else NA_character_
  }, character(1))
  kinds <- kinds[!is.na(kinds)]
  if (!length(kinds)) {
    return(invisible())
  }
  counts <- table(factor(kinds, levels = unique(kinds)))
  what <- paste0(names(counts), ifelse(counts > 1, "s", ""), " (", as.integer(counts), ")", collapse = ", ")
  warn_left_out(
    "Left out of {where}: {what}, which {where} has no place for.",
    class = "officer_left_out_runs"
  )
}

warn_hansi_left_out <- function(where, value) {
  pars <- if (inherits(value, "fpar")) list(value) else value
  chunks <- unlist(lapply(pars, function(p) if (inherits(p, "fpar")) p$chunks), recursive = FALSE)
  asked <- vapply(chunks, function(chunk) {
    pr <- if (is.list(chunk)) chunk$pr
    !is.null(pr) && !is.na(pr$hansi.family) &&
      !identical(pr$hansi.family, pr$font.family)
  }, logical(1))
  if (!any(asked)) {
    return(invisible())
  }
  warn_left_out(
    "Left out of {where}: high ANSI font, which {where} has no place for.",
    class = "officer_left_out_style"
  )
}


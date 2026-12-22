# The objects that other packages place in a document, and how.
#
# `ph_with()` and `body_add()` dispatch on the class of `value`. Some classes
# belong to companion packages: their `ph_with()` method is registered when
# the package is loaded, so that an object read back with `readRDS()` in a
# session where the package is not loaded finds no method. And none of them
# registers a `body_add()` method: each has a function of its own. The default
# methods below say so, rather than R's "no applicable method".
companion_classes <- list(
  flextable = list(package = "flextable", body_add = "body_add_flextable"),
  ms_chart = list(package = "mschart", body_add = "body_add_chart"),
  dml = list(package = "rvg", body_add = "body_add_vg")
)

value_class <- function(value) {
  cls <- class(value)
  known <- intersect(cls, names(companion_classes))
  list(shown = cls[[1]], known = if (length(known)) known[[1]] else NULL)
}

#' @export
#' @describeIn ph_with the objects `ph_with()` cannot place. An object of a
#' companion package ('flextable', 'mschart', 'rvg') is placed by a method of
#' that package, which has to be loaded: the error says which one.
ph_with.default <- function(x, value, location, ...) {
  cls <- value_class(value)
  if (!is.null(cls$known)) {
    pkg <- companion_classes[[cls$known]]$package
    cli::cli_abort(
      c(
        "{.fn ph_with} places a {.cls {cls$shown}} with a method of package {.pkg {pkg}}, which is not loaded.",
        "i" = "Load it with {.code library({pkg})} before calling {.fn ph_with}."
      ),
      call = call("ph_with")
    )
  }
  cli::cli_abort(
    c(
      "{.fn ph_with} cannot place an object of class {.cls {class(value)}}.",
      "i" = "See {.help officer::ph_with} for the objects it places."
    ),
    call = call("ph_with")
  )
}

#' @export
#' @describeIn body_add the objects `body_add()` cannot add. A table of
#' 'flextable', a chart of 'mschart' and a graphic of 'rvg' are added with
#' the function of their package: the error names it.
body_add.default <- function(x, value, ...) {
  cls <- value_class(value)
  if (!is.null(cls$known)) {
    spec <- companion_classes[[cls$known]]
    fun <- paste0(spec$package, "::", spec$body_add)
    cli::cli_abort(
      c(
        "{.fn body_add} does not add a {.cls {cls$shown}}.",
        "i" = "Use {.fn {fun}}."
      ),
      call = call("body_add")
    )
  }
  cli::cli_abort(
    c(
      "{.fn body_add} cannot add an object of class {.cls {class(value)}}.",
      "i" = "See {.help officer::body_add} for the objects it adds."
    ),
    call = call("body_add")
  )
}

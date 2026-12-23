# R/utils.R

#' Identify what prefix a function will receive
#'
#' Useful for inspecting the registry without running a full translation.
#'
#' @param fn Character vector of function names.
#' @return Character vector: `"legacy"`, `"xlfn"`, or `"xlws"`. Names that
#'   are not in the registry (defined names, user-defined functions) are
#'   `"legacy"`: they are stored without prefix.
#' @export
#' @examples
#' function_prefix(c("SUM", "SEQUENCE", "FILTER", "LAMBDA", "XLOOKUP"))
function_prefix <- function(fn) {
  vapply(toupper(fn), .prefix_for, character(1), USE.NAMES = FALSE)
}

#' Check whether a formula is already in OOXML storage format
#'
#' A formula is considered "already OOXML" if it contains at least one
#' `_xlfn.`, `_xlws.`, `_xlpm.`, or `_xleta.` token.
#'
#' @param formula Character scalar.
#' @return Logical.
#' @export
#' @examples
#' is_ooxml("=_xlfn.SEQUENCE(10)")   # TRUE
#' is_ooxml("=SEQUENCE(10)")          # FALSE
is_ooxml <- function(formula) {
  grepl("_xlfn\\.|_xlws\\.|_xlpm\\.|_xleta\\.", formula)
}

#' Round-trip a formula through OOXML and back
#'
#' Converts to OOXML then back to user-facing form. Useful for testing
#' idempotency.
#'
#' @param formula  Character scalar.
#' @param locale   Locale for input formula (passed to [to_xml()]).
#' @param out_locale Locale for output (passed to [from_xml()]).
#'
#' @return Named list with `xml` (OOXML form) and `formula` (round-tripped
#'   user-facing form).
#' @export
#' @examples
#' round_trip("=LAMBDA(x, x * 2)(5)")
round_trip <- function(formula, locale = NULL, out_locale = NULL) {
  xml <- to_xml(formula, locale = locale)
  out <- from_xml(xml,   locale = out_locale)
  list(xml = xml, formula = out)
}

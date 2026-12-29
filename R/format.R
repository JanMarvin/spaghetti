#' Indent a formula over several lines
#'
#' Formulas are often written on a single line. `format_formula()` breaks one
#' that is too long: every argument goes on its own line and nested functions
#' are indented. What fits on a line stays on one. Line breaks and blanks
#' between the parts of a formula have no meaning, so the result can be written
#' to a workbook and gives the same value.
#'
#' * Names and values of `LET()`, and pairs of arguments in `IFS()`,
#'   `SWITCH()`, `SUMIFS()` and similar functions stay together.
#' * Long calculations are broken in front of the operator that is evaluated
#'   last.
#' * Texts, references and array constants are not changed. The blank between two
#'   ranges, which is their intersection, is kept.
#' * Existing line breaks and blanks are replaced, so the result does not depend
#'   on how the formula was written.
#'
#' A formula with missing or extra brackets is returned as it is, with a
#' warning. So is one that has more than 8192 characters once it is indented.
#'
#' @param formula Character vector of formulas, with or without leading `=`,
#'   in user-facing or in storage format.
#' @param width Number of characters per line to aim for. `Inf` puts the
#'   formula on a single line.
#' @param indent Number of blanks for each level.
#' @inheritParams check_formula
#'
#' @return Character vector of formulas, with `"\n"` between the lines. In a
#'   workbook the cell needs wrapped text only if the formula itself is shown.
#' @seealso [xlex()] for the structure of a formula.
#' @export
#' @examples
#' f <- paste0(
#'   "=IF(ISNA(VLOOKUP(A2,Prices!$A$2:$D$500,4,FALSE)),\"not found\",",
#'   "IF(B2>100,VLOOKUP(A2,Prices!$A$2:$D$500,4,FALSE)*0.9,",
#'   "VLOOKUP(A2,Prices!$A$2:$D$500,4,FALSE)))"
#' )
#' cat(format_formula(f))
#' cat(format_formula("=LET(net,SUM(B2:B9),tax,net*0.19,net+tax)", width = 20))
#' # back to a single line
#' format_formula("=SUM(\n  A1:A3,\n  5\n)", width = Inf)
format_formula <- function(formula, width = 80, indent = 2, locale = NULL, dec = NULL) {
  stopifnot(is.character(formula), is.numeric(width), length(width) == 1L, width > 0, is.numeric(indent), length(indent) == 1L, indent >= 0,
            is.null(dec) || dec %in% c(".", ","))
  sep <- .get_sep(locale, dec)
  # the position of the first pair of arguments
  pairs_from <- c(LET = 1L, IFS = 1L, COUNTIFS = 1L, SWITCH = 2L, SUMIFS = 2L, AVERAGEIFS = 2L, MAXIFS = 2L, MINIFS = 2L)
  # what is evaluated last has the lowest number
  rank <- c("=" = 1, "<" = 1, ">" = 1, "<=" = 1, ">=" = 1, "<>" = 1, "&" = 2, "+" = 3, "-" = 3, "*" = 4, "/" = 4, "^" = 5)

  # An expression is a list of pieces: a text, an operator, or a group, which is
  # a pair of brackets with its arguments. `flat` is all of it on one line.
  # The pieces are put into lines from the outside to the inside.
  lay_out <- function(expr, level, used) {
    if (used + nchar(expr$flat) <= width || !any(vapply(expr$pieces, function(p) p$kind != "text", NA))) return(expr$flat)
    ranks <- vapply(expr$pieces, function(p) if (p$kind == "operator") rank[[p$text]] else Inf, 0)
    # one group with little around it is broken inside, a calculation in front of
    # its operators
    if (min(ranks) < 5) {
      at <- which(ranks == min(ranks))
      from <- c(1L, at + 1L)
      to <- c(at - 1L, length(ranks))
      out <- character(0)
      for (i in seq_along(from)) {
        pieces <- expr$pieces[from[i]:to[i]]
        part <- list(pieces = pieces, flat = paste(vapply(pieces, function(p) p$flat, ""), collapse = ""))
        sign <- if (i > 1L) paste0(expr$pieces[[at[i - 1L]]]$text, " ") else ""
        out <- c(out, paste0(sign, lay_out(part, level, level + nchar(sign))))
      }
      return(paste(out, collapse = paste0("\n", strrep(" ", level))))
    }
    out <- ""
    for (p in expr$pieces) {
      if (p$kind != "group" || length(p$args) == 0L || used + nchar(p$flat) <= width) {
        out <- paste0(out, p$flat)
        next
      }
      inner <- level + indent
      lines <- character(0)
      k <- 1L
      count <- length(p$args)
      while (k <= count) {
        first <- p$args[[k]]
        paired <- !is.na(p$pairs) && k >= p$pairs && k < count
        # the separator behind it needs a place, too
        if (paired && (p$fn == "LET" || inner + nchar(first$flat) + nchar(p$args[[k + 1L]]$flat) + 3L <= width)) {
          start <- paste0(first$flat, p$sep, " ")
          lines <- c(lines, paste0(start, lay_out(p$args[[k + 1L]], inner, inner + nchar(start) + 1L)))
          k <- k + 2L
        } else {
          lines <- c(lines, lay_out(first, inner, inner + 1L))
          k <- k + 1L
        }
      }
      blank <- strrep(" ", inner)
      out <- paste0(out, p$text, "(\n", blank, paste(lines, collapse = paste0(p$sep, "\n", blank)), "\n", strrep(" ", level), ")")
    }
    out
  }

  out <- formula
  for (i in which(!is.na(formula) & nzchar(formula))) {
    tokens <- .tokenise(formula[i], sep = sep)
    val <- vapply(tokens, function(tok) tok$val, "")
    type <- vapply(tokens, function(tok) tok$type, "")
    n <- length(tokens)
    blank <- type == TOKEN_TYPES$OTHER & grepl("^[[:space:]]+$", val)

    # frames[[1]] is the formula, the others are the open brackets
    frames <- list(list(text = "", fn = "", args = list(), pieces = list()))
    balanced <- TRUE
    # is the last token the end of a value?
    value <- FALSE
    k <- 1L
    while (k <= n) {
      top <- length(frames)
      v <- val[k]
      if (blank[k]) {
        following <- which(!blank & seq_len(n) > k)
        k_next <- if (length(following) > 0L) following[1L] else 0L
        starts <- k_next > 0L && (type[k_next] %in% c(TOKEN_TYPES$REF, TOKEN_TYPES$IDENT, TOKEN_TYPES$FUNC) || val[k_next] %in% c("(", "@"))
        # two values next to each other: the intersection
        if (value && starts) {
          frames[[top]]$pieces <- c(frames[[top]]$pieces, list(list(kind = "text", text = " ", flat = " ")))
          value <- FALSE
        }
        k <- if (k_next > 0L) k_next else n + 1L
        next
      }
      if (type[k] == TOKEN_TYPES$FUNC) {
        fn <- toupper(.locale_to_english(.strip_prefix(v), locale))
        frames[[top + 1L]] <- list(text = v, fn = fn, args = list(), pieces = list())
        # the bracket belongs to it
        k <- k + 1L
        while (k <= n && blank[k]) k <- k + 1L
        if (k > n || val[k] != "(") {
          balanced <- FALSE
          break
        }
        value <- FALSE
      } else if (type[k] == TOKEN_TYPES$OTHER && v == "(") {
        frames[[top + 1L]] <- list(text = "", fn = "", args = list(), pieces = list())
        value <- FALSE
      } else if (type[k] == TOKEN_TYPES$OTHER && v == ")") {
        if (top == 1L) {
          balanced <- FALSE
          break
        }
        frame <- frames[[top]]
        args <- frame$args
        # SUM() has no argument, SUM(1,) has two
        if (length(args) > 0L || length(frame$pieces) > 0L) {
          args <- c(args, list(list(pieces = frame$pieces, flat = paste(vapply(frame$pieces, function(p) p$flat, ""), collapse = ""))))
        }
        group <- list(kind = "group", text = frame$text, fn = frame$fn, args = args, sep = sep, pairs = pairs_from[frame$fn],
                      flat = paste0(frame$text, "(", paste(vapply(args, function(a) a$flat, ""), collapse = paste0(sep, " ")), ")"))
        frames <- frames[-top]
        frames[[top - 1L]]$pieces <- c(frames[[top - 1L]]$pieces, list(group))
        value <- TRUE
      } else if (type[k] == TOKEN_TYPES$OTHER && v == sep && top > 1L) {
        pieces <- frames[[top]]$pieces
        frames[[top]]$args <- c(frames[[top]]$args, list(list(pieces = pieces, flat = paste(vapply(pieces, function(p) p$flat, ""), collapse = ""))))
        frames[[top]]$pieces <- list()
        value <- FALSE
      } else if (type[k] == TOKEN_TYPES$OTHER && v %in% names(rank) && value) {
        if (k < n && paste0(v, val[k + 1L]) %in% c("<=", ">=", "<>")) {
          k <- k + 1L
          v <- paste0(v, val[k])
        }
        frames[[top]]$pieces <- c(frames[[top]]$pieces, list(list(kind = "operator", text = v, flat = if (v == "^") v else paste0(" ", v, " "))))
        value <- FALSE
      } else {
        # a sign in front of a value, a range operator, or the value
        frames[[top]]$pieces <- c(frames[[top]]$pieces, list(list(kind = "text", text = v, flat = v)))
        value <- !(type[k] == TOKEN_TYPES$IMPLICIT || v %in% c("+", "-", ":", ".", sep))
      }
      k <- k + 1L
    }
    if (!balanced || length(frames) != 1L) {
      warning("the brackets do not match, the formula is not changed: ", formula[i], call. = FALSE)
      next
    }
    pieces <- frames[[1L]]$pieces
    start <- if (startsWith(formula[i], "=")) "=" else ""
    whole <- list(pieces = pieces, flat = paste(vapply(pieces, function(p) p$flat, ""), collapse = ""))
    text <- paste0(start, lay_out(whole, 0, nchar(start)))
    if (nchar(text) > 8192L) {
      warning("the indented formula has more than 8192 characters, the formula is not changed", call. = FALSE)
      next
    }
    out[i] <- text
  }
  out
}

# R/check.R

#' Check a formula for unknown function names and other problems
#'
#' Tokenises a formula and reports any function names that are not in the
#' function registry, with spelling suggestions for likely typos. With
#' `full = TRUE` the formula is also checked for problems that make
#' spreadsheet software reject it or return an error.
#'
#' Unlike `to_xml()`, this does not translate — it is a pure linting pass.
#'
#' The full check reports these types:
#' * `"function"`: unknown function name.
#' * `"bracket"`: missing or extra `(`, `[` or `{`, or empty brackets.
#' * `"quote"`: unclosed text or quoted sheet name.
#' * `"text"`: a text constant with more than 4095 characters, or 255 in a
#'   formula in storage format, where `_LONGTEXT` holds the pieces of it.
#' * `"syntax"`: empty formula, operator without operand, a number or text
#'   next to another operand without operator, or `;` where the argument
#'   separator is `,`.
#' * `"arguments"`: wrong number of arguments. Functions without a documented
#'   number of arguments are not checked.
#' * `"value"`: a constant outside of the documented values of an argument.
#'   Only constants written in the formula are checked.
#' * `"format"`: a format code in `TEXT` that gives an error in every language:
#'   an unclosed text or bracket, more than four sections, a missing character
#'   at the end, more than 125 characters of text in a row, or `@`, `/`, digits
#'   and conditions where they are not allowed.
#'   Letters of dates and times depend on the language and are not checked.
#' * `"array"`: rows of an array constant differ in length (only for formulas
#'   with `,` as argument separator).
#' * `"nesting"`: more than 64 levels of nested functions.
#' * `"eta"`: in a formula in storage format, a built-in function passed as a
#'   value without `_xleta.`.
#' * `"reference"`: a reference beyond the last cell, `XFD1048576`. Without
#'   `$`, a text such as `XFE1` can be a defined name and the message says so.
#'   Names of four or more letters followed by digits are not reported. Also a
#'   constant or a calculation where a function needs a reference, such as
#'   `COUNTIF(A1:A3*2, 1)`, or an omitted one, such as `SUBTOTAL(1, A1:A3, )`,
#'   which makes a file in need of repair. `#REF!` is accepted, other errors
#'   such as `#N/A` are not.
#'
#' Names bound by `LET` or `LAMBDA` and the `_TRO_` functions of the storage
#' format are not reported as unknown when `full = TRUE`.
#'
#' Arguments and constants are not checked in a formula with missing or extra
#' brackets or unclosed quotes.
#'
#' @param formula  Character scalar or vector of formulas, with or without
#'                 leading `=`.
#' @param locale   Locale code or NULL. When set, localised names are
#'                 translated before checking.
#' @param dec      Decimal mark of the numbers in the formula, `"."` or `","`.
#'                 NULL takes the one of the language. With a decimal comma
#'                 arguments are separated by `;`.
#' @param full     Logical. If `TRUE`, run all checks instead of only looking
#'                 for unknown function names.
#' @param quiet    Logical. If `TRUE`, there is no message for formulas
#'                 without a finding.
#'
#' @return A data frame with columns `formula`, `fn`, `suggestion`.
#'   `fn` is the unknown function name. `suggestion` is a comma-separated
#'   string of close matches, or `NA` if no suggestion was found.
#'   With `full = TRUE` there are three more columns: `position`, the position
#'   of the finding in `formula` in characters, `type` (see above) and
#'   `message`. `fn` and `suggestion` are `NA` for all types but `"function"`.
#'   Returns an empty data frame (invisibly) if no issues are found.
#'
#' @export
#' @examples
#' check_formula("=SUIM(A1:A10)")          # typo: SUIM -> SUM
#' check_formula("=VLOKUP(A1,B:B,2,0)")    # typo: VLOKUP -> VLOOKUP
#' check_formula(c("=SUM(A1)", "=FLITER(A1:A10,B1:B10>0)"))
#'
#' check_formula("=IF(A1>0, ROUND(A1), 0", full = TRUE)
#' check_formula(c("=WEEKNUM(A1,22)", "=A1+"), full = TRUE)
check_formula <- function(formula, locale = NULL, full = FALSE, quiet = FALSE, dec = NULL) {
  stopifnot(is.character(formula), is.null(dec) || dec %in% c(".", ","), isTRUE(full) || isFALSE(full), isTRUE(quiet) || isFALSE(quiet))

  all_known <- .spaghetti_env$ALL_KNOWN
  local_sep <- .get_sep(locale, dec)
  issues    <- list()

  for (f in formula) {
    if (full) {
      if (!is.na(f)) issues <- c(issues, .check_full(f, locale, local_sep))
      next
    }
    if (is.na(f) || !nzchar(f)) next
    tokens <- .tokenise(f, sep = local_sep)

    for (tok in tokens) {
      if (tok$type != TOKEN_TYPES$FUNC) next

      fn_raw <- .strip_prefix(tok$val)
      fn_en  <- toupper(.locale_to_english(fn_raw, locale))

      if (!fn_en %in% all_known) {
        suggestions <- .spell_suggest(fn_en)
        issues[[length(issues) + 1L]] <- data.frame(
          formula    = f,
          fn         = fn_en,
          suggestion = if (length(suggestions) > 0L)
            paste(suggestions, collapse = ", ")
          else NA_character_,
          stringsAsFactors = FALSE
        )
      }
    }
  }

  if (length(issues) == 0L) {
    empty <- data.frame(
      formula = character(0), fn = character(0),
      suggestion = character(0), stringsAsFactors = FALSE
    )
    if (full) {
      empty$position <- integer(0)
      empty$type     <- character(0)
      empty$message  <- character(0)
      if (!quiet) message("No problems found.")
    } else {
      if (!quiet) message("No unknown functions found.")
    }
    return(invisible(empty))
  }

  do.call(rbind, issues)
}

# All checks of one formula. Returns a list of one row data frames, ordered by
# position.
.check_full <- function(formula, locale, sep) {
  chars     <- strsplit(formula, "", fixed = TRUE)[[1L]]
  found     <- list()
  # findings on arguments, dropped if brackets or quotes are broken
  arg_found <- list()
  broken    <- FALSE

  add <- function(position, type, message, fn = NA_character_, suggestion = NA_character_) {
    data.frame(formula = formula, fn = fn, suggestion = suggestion,
               position = as.integer(position), type = type, message = message,
               stringsAsFactors = FALSE)
  }

  body <- if (startsWith(formula, "=")) substring(formula, 2L) else formula
  if (!nzchar(trimws(body))) return(list(add(1L, "syntax", "empty formula")))

  # Quotes inside of square brackets belong to a column name, such as the
  # escape in Table1['#Items]. Mask them, the length stays the same.
  masked <- chars
  depth <- 0L
  quote <- ""
  i <- 1L
  while (i <= length(chars)) {
    ch <- chars[i]
    if (nzchar(quote)) {
      if (ch == quote) quote <- ""
    } else if (depth > 0L && ch == "'") {
      masked[i] <- "x"
      if (i < length(chars)) masked[i + 1L] <- "x"
      i <- i + 1L
    } else if (depth > 0L && ch == '"') {
      masked[i] <- "x"
    } else if (ch == '"' || ch == "'") {
      quote <- ch
    } else if (ch == "[") {
      depth <- depth + 1L
    } else if (ch == "]") {
      depth <- depth - 1L
    }
    i <- i + 1L
  }
  tokens <- .tokenise(paste(masked, collapse = ""), sep = sep)
  n <- length(tokens)

  # position of every token in the formula; merged ranges lost their spaces
  position <- integer(n)
  at <- if (startsWith(formula, "=")) 2L else 1L
  for (k in seq_len(n)) {
    val <- strsplit(tokens[[k]]$val, "", fixed = TRUE)[[1L]]
    for (j in seq_along(val)) {
      while (at < length(masked) && masked[at] != val[j]) at <- at + 1L
      if (j == 1L) position[k] <- at
      at <- at + 1L
    }
  }

  worksheet_fns <- .spaghetti_env$WORKSHEET
  # the argument of these functions that takes a function; MAP takes it last
  eta_slot <- c(BYROW = 2L, BYCOL = 2L, REDUCE = 3L, SCAN = 3L, MAKEARRAY = 3L,
                GROUPBY = 3L, PIVOTBY = 4L, MAP = 0L)
  storage <- is_ooxml(formula)

  frames    <- list()      # open round brackets
  squares   <- integer(0)  # positions of open square brackets
  bound     <- character(0) # names of LET and LAMBDA
  bound_fn  <- character(0) # those of LET that are a LAMBDA
  pending   <- NULL        # function name waiting for its bracket
  prev      <- "start"     # start, open, sep, operator, operand
  prev_val  <- ""
  prev_pos  <- 0L
  last_end  <- 0L
  last_constant <- FALSE
  deepest   <- FALSE

  for (k in seq_len(n)) {
    type <- tokens[[k]]$type
    val  <- tokens[[k]]$val
    pos  <- position[k]
    other <- type == TOKEN_TYPES$OTHER
    if (other && !nzchar(trimws(val))) next
    first <- substr(val, 1L, 1L)

    # unclosed text, quoted sheet name or array constant
    if (type == TOKEN_TYPES$STRING || (other && first == "'")) {
      quotes <- sum(strsplit(val, "", fixed = TRUE)[[1L]] == first)
      if (quotes %% 2L == 1L) {
        found <- c(found, list(add(pos, "quote", if (first == "'") "unclosed quoted sheet name" else "unclosed text")))
        broken <- TRUE
      } else if (type == TOKEN_TYPES$STRING) {
        # a doubled quote is one character; a file holds 255 of them, more are stored with _LONGTEXT
        size <- nchar(val) - 2L - (quotes - 2L) / 2L
        limit <- if (storage) 255L else 4095L
        if (size > limit) found <- c(found, list(add(pos, "text", paste0("text with ", size, " characters, the limit is ", limit))))
      }
    }

    # square brackets of references; they can be spread over several tokens
    if (type == TOKEN_TYPES$REF || (other && first == "[") || (other && val == "]")) {
      quoted <- FALSE
      at <- pos - 1L
      for (ch in strsplit(val, "", fixed = TRUE)[[1L]]) {
        at <- at + 1L
        if (ch == "'") {
          quoted <- !quoted
        } else if (!quoted && ch == "[") {
          squares <- c(squares, at)
        } else if (!quoted && ch == "]") {
          if (length(squares) == 0L) {
            found <- c(found, list(add(at, "bracket", "extra ']'")))
            broken <- TRUE
          } else {
            squares <- squares[-length(squares)]
          }
        }
      }
    }

    # what kind of token is this?
    kind <- "operand"
    if (length(squares) > 0L || (other && val %in% c("[", "]"))) {
      kind <- "operand"
    } else if (type == TOKEN_TYPES$IMPLICIT) {
      kind <- "prefix"
    } else if (type == TOKEN_TYPES$ANCHOR) {
      kind <- "postfix"
    } else if (type == TOKEN_TYPES$FUNC) {
      kind <- "function"
    } else if (other) {
      if (val == "(") {
        kind <- "open"
      } else if (val == ")") {
        kind <- "close"
      } else if (val == sep) {
        kind <- "sep"
      } else if (val %in% c("+", "-")) {
        kind <- if (prev == "operand") "operator" else "prefix"
      } else if (val %in% c("*", "/", "^", "&", "=", "<", ">", ":")) {
        kind <- "operator"
      } else if (val == "%") {
        kind <- "postfix"
      }
    }

    # a space intersects two references, a number or a text needs an operator
    constant <- type == TOKEN_TYPES$STRING || (other && grepl("^([0-9]|[.,][0-9])", val))
    if (kind %in% c("operand", "function") && prev == "operand" && length(squares) == 0L && pos > last_end && (constant || last_constant)) {
      found <- c(found, list(add(pos, "syntax", paste0("missing operator before '", val, "'"))))
    }
    last_constant <- constant
    last_end <- pos + nchar(val)

    # <=, >= and <> arrive as two tokens
    if (kind == "operator" && prev == "operator" && pos == prev_pos + 1L &&
        paste0(prev_val, val) %in% c("<=", ">=", "<>")) {
      prev_val <- paste0(prev_val, val)
      prev_pos <- pos
      next
    }

    if (kind %in% c("operator", "postfix") && prev != "operand") {
      found <- c(found, list(add(pos, "syntax", paste0("missing operand before '", val, "'"))))
    }
    if (kind %in% c("close", "sep") && prev %in% c("operator", "prefix")) {
      found <- c(found, list(add(prev_pos, "syntax", paste0("missing operand after '", prev_val, "'"))))
    }

    top <- length(frames)
    # collect the tokens of the current argument of every open function
    if (top > 0L && kind != "sep" && kind != "close") {
      for (j in seq_len(top)) frames[[j]]$content <- TRUE
      frames[[top]]$arg <- c(frames[[top]]$arg, list(list(type = type, val = val, pos = pos, kind = kind)))
    }

    if (other && val == ";" && sep == "," && length(squares) == 0L) {
      found <- c(found, list(add(pos, "syntax", "unexpected ';', the argument separator is ','")))
      if (top > 0L) frames[[top]]$unsure <- TRUE
    }
    # a comma can be a decimal mark or a separator in other locales
    if (other && val == "," && sep == ";" && top > 0L) frames[[top]]$unsure <- TRUE

    # array constants
    if (other && first == "{") {
      rows <- integer(0)
      columns <- 1L
      level <- 0L
      quoted <- FALSE
      for (ch in strsplit(val, "", fixed = TRUE)[[1L]]) {
        if (ch == '"') {
          quoted <- !quoted
        } else if (!quoted && ch == "{") {
          level <- level + 1L
        } else if (!quoted && ch == "}") {
          level <- level - 1L
        } else if (!quoted && ch == ",") {
          columns <- columns + 1L
        } else if (!quoted && ch == ";") {
          rows <- c(rows, columns)
          columns <- 1L
        }
      }
      rows <- c(rows, columns)
      if (quoted) {
        found <- c(found, list(add(pos, "quote", "unclosed text in array constant")))
        broken <- TRUE
      } else if (level > 0L) {
        found <- c(found, list(add(pos, "bracket", "missing '}'")))
        broken <- TRUE
      } else if (sep == "," && length(unique(rows)) > 1L) {
        found <- c(found, list(add(pos, "array", "rows of the array constant differ in length")))
      }
    } else if (other && val == "}") {
      found <- c(found, list(add(pos, "bracket", "extra '}'")))
      broken <- TRUE
    }

    # references beyond the last cell
    if (type == TOKEN_TYPES$REF && length(squares) == 0L && !grepl("[", sub("^.*!", "", val), fixed = TRUE)) {
      area <- sub("^.*!", "", val)
      # the lexer splits names such as Sheet1!abc1_x; do not report a part
      split_name <- k < n && substr(tokens[[k + 1L]]$val, 1L, 1L) %in% c("_", ".") &&
        position[k + 1L] == pos + nchar(val)
      for (part in strsplit(area, ":", fixed = TRUE)[[1L]]) {
        plain <- toupper(gsub("$", "", trimws(part), fixed = TRUE))
        column <- sub("[0-9]+$", "", plain)
        row <- substring(plain, nchar(column) + 1L)
        beyond <- nchar(column) > 3L || (nchar(column) == 3L && match(substr(column, 1L, 1L), LETTERS) * 676L +
                                           match(substr(column, 2L, 2L), LETTERS) * 26L +
                                           match(substr(column, 3L, 3L), LETTERS) > 16384L)
        beyond <- beyond || (nzchar(row) && as.numeric(row) > 1048576)
        if (!beyond || split_name) next
        if (grepl("$", part, fixed = TRUE) || !nzchar(column)) {
          found <- c(found, list(add(pos, "reference", paste0("'", part, "' is beyond the last cell XFD1048576"))))
        } else if (nzchar(row) && nchar(column) <= 3L) {
          found <- c(found, list(add(pos, "reference", paste0(
            "hint: '", part, "' is beyond the last cell XFD1048576, it can only be a defined name"
          ))))
        }
      }
    }

    if (kind == "function") {
      fn <- toupper(.locale_to_english(.strip_prefix(val), locale))
      # names of LET and LAMBDA and the trim reference functions of the storage
      # format are not in the registry, but they are fine
      if (fn == "LAMBDA" && prev == "sep" && top > 0L && frames[[top]]$fn == "LET" && frames[[top]]$seps %% 2L == 1L) {
        bound_fn <- c(bound_fn, bound[length(bound)])
      }
      local_name <- startsWith(val, "_xlpm.") || fn %in% bound_fn || (fn %in% bound && !fn %in% worksheet_fns)
      if (!fn %in% .spaghetti_env$ALL_KNOWN && !local_name && !startsWith(fn, "_TRO_") && fn != "_LONGTEXT") {
        suggestions <- .spell_suggest(fn)
        found <- c(found, list(add(
          pos, "function", paste0("unknown function ", fn), fn = fn,
          suggestion = if (length(suggestions) > 0L) paste(suggestions, collapse = ", ") else NA_character_
        )))
      }
      if (local_name) fn <- ""
      pending <- list(fn = fn, pos = pos)
    } else if (kind == "open") {
      frame <- list(fn = "", pos = pos, call = FALSE, value_call = prev == "operand", seps = 0L,
                    content = FALSE, unsure = FALSE, arg = list(), args = list())
      if (!is.null(pending)) {
        frame$fn <- pending$fn
        frame$pos <- pending$pos
        frame$call <- TRUE
        frame$value_call <- FALSE
        pending <- NULL
      }
      frames <- c(frames, list(frame))
      calls <- sum(vapply(frames, function(x) x$call, logical(1)))
      if (calls > 64L && !deepest) {
        found <- c(found, list(add(frame$pos, "nesting", "functions are nested deeper than 64 levels")))
        deepest <- TRUE
      }
    } else if (kind == "sep") {
      if (top == 0L || (!frames[[top]]$call && !frames[[top]]$value_call)) {
        # union of references
        if (prev %in% c("start", "open", "sep")) {
          found <- c(found, list(add(pos, "syntax", paste0("missing operand before '", val, "'"))))
        }
      }
      if (top > 0L) {
        arg <- frames[[top]]$arg
        if (frames[[top]]$fn %in% c("LET", "LAMBDA") && length(arg) == 1L) {
          bound <- c(bound, toupper(.strip_prefix(arg[[1L]]$val)))
          # LET(A1, 1, A1): a cell is no name
          if ((frames[[top]]$fn == "LAMBDA" || frames[[top]]$seps %% 2L == 0L) && arg[[1L]]$type == TOKEN_TYPES$REF && !.beyond_last_cell(arg[[1L]]$val)) {
            found <- c(found, list(add(arg[[1L]]$pos, "arguments", paste0(arg[[1L]]$val, " is a reference, ", frames[[top]]$fn, " needs a name"))))
          }
        }
        frames[[top]]$args <- c(frames[[top]]$args, list(arg))
        frames[[top]]$arg <- list()
        frames[[top]]$seps <- frames[[top]]$seps + 1L
      }
    } else if (kind == "close") {
      if (top == 0L) {
        found <- c(found, list(add(pos, "bracket", "extra ')'")))
        broken <- TRUE
        kind <- "operand"
      } else {
        frame <- frames[[top]]
        frames <- frames[-top]
        args <- c(frame$args, list(frame$arg))
        count <- if (frame$seps == 0L && !frame$content) 0L else length(args)
        kind <- "operand"

        if (!frame$call && !frame$value_call) {
          if (count == 0L) {
            found <- c(found, list(add(frame$pos, "bracket", "empty brackets")))
          } else if (prev == "sep") {
            found <- c(found, list(add(pos, "syntax", "missing operand before ')'")))
          }
        }

        fn <- frame$fn
        lo <- unname(.spaghetti_env$MIN_ARGS[fn])
        hi <- unname(.spaghetti_env$MAX_ARGS[fn])
        if (frame$call && !frame$unsure && !is.na(lo)) {
          wrong <- ""
          if (count < lo || count > hi) {
            wrong <- paste0(fn, " takes ", if (lo == hi) lo else paste(lo, "to", hi),
                            if (hi == 1L) " argument" else " arguments", ", not ", count)
          } else if (fn %in% .spaghetti_env$PAIRED_ARGS && (count - lo) %% 2L != 0L) {
            wrong <- paste0("the arguments of ", fn, " come in pairs, one is missing or extra")
          }
          if (fn == "SORTBY" && count == 4L) wrong <- "SORTBY does not take 4 arguments, the last order is missing"
          if (nzchar(wrong)) arg_found <- c(arg_found, list(add(frame$pos, "arguments", wrong)))
        }

        if (frame$call && !frame$unsure) {
          # constants with a documented set of values
          for (rule in .spaghetti_env$ARGUMENT_VALUES) {
            if (rule[[1L]] != fn || rule[[2L]] > count) next
            arg <- args[[rule[[2L]]]]
            sign <- 1
            if (length(arg) == 2L && arg[[1L]]$val %in% c("+", "-")) {
              if (arg[[1L]]$val == "-") sign <- -1
              arg <- arg[2L]
            }
            if (length(arg) != 1L) next
            text <- arg[[1L]]$val
            allowed <- rule[[3L]]
            if (is.character(allowed)) {
              if (arg[[1L]]$type != TOKEN_TYPES$STRING) next
              bad <- !toupper(substr(text, 2L, nchar(text) - 1L)) %in% allowed
            } else {
              if (arg[[1L]]$type != TOKEN_TYPES$OTHER) next
              number <- suppressWarnings(as.numeric(text))
              if (is.na(number)) next
              bad <- !trunc(sign * number) %in% allowed
              if (sign < 0) text <- paste0("-", text)
            }
            if (bad) {
              arg_found <- c(arg_found, list(add(arg[[1L]]$pos, "value", paste0(
                text, " is not a value of argument ", rule[[2L]], " of ", fn
              ))))
            }
          }

          # arguments that have to be references
          for (rule in .spaghetti_env$REFERENCE_ARGS) {
            if (rule[[1L]] != fn || rule[[2L]] > count) next
            for (slot in if (rule[[3L]] == 0L) rule[[2L]] else seq(rule[[2L]], count, by = rule[[3L]])) {
              arg <- args[[slot]]
              if (length(arg) == 0L) {
                arg_found <- c(arg_found, list(add(frame$pos, "reference", paste0("argument ", slot, " of ", fn, " has to be a reference and cannot be omitted"))))
                next
              }
              lead <- arg[[1L]]
              signs <- vapply(arg, function(x) (x$kind == "operator" && x$val != ":") || (x$kind == "prefix" && x$val != "@") || x$val == "%", logical(1))
              called <- if (lead$kind == "function") toupper(.locale_to_english(.strip_prefix(lead$val), locale)) else ""
              bad <- any(signs) || (lead$kind == "operand" && (lead$type == TOKEN_TYPES$STRING || grepl("^([0-9.]|[{]|#[^R])", lead$val) || toupper(lead$val) %in% c("TRUE", "FALSE")) && length(arg) == 1L) ||
                (called %in% worksheet_fns && !called %in% .spaghetti_env$REFERENCE_FNS && length(arg) == 2L)
              if (bad) arg_found <- c(arg_found, list(add(lead$pos, "reference", paste0("argument ", slot, " of ", fn, " has to be a reference"))))
            }
          }

          # the format code of TEXT
          if (fn == "TEXT" && count == 2L && length(args[[2L]]) == 1L && args[[2L]][[1L]]$type == TOKEN_TYPES$STRING) {
            code <- args[[2L]][[1L]]$val
            code <- gsub("\"\"", "\"", substr(code, 2L, nchar(code) - 1L), fixed = TRUE)
            chars <- strsplit(code, "", fixed = TRUE)[[1L]]
            size <- length(chars)
            section <- 1L
            # sections with @, digits and conditions, and the number of slashes and letters of each
            with_at <- with_digit <- with_cond <- integer(0)
            slashes <- letters_in <- integer(size + 1L)
            # characters shown as they are, without another code between them
            plain <- 0L
            wrong <- if (size > 255L) "it has more than 255 characters" else ""
            at <- 1L
            while (at <= size && !nzchar(wrong)) {
              ch <- chars[at]
              if (ch == "\"") {
                close <- at + 1L
                while (close <= size && chars[close] != "\"") close <- close + 1L
                if (close > size) wrong <- "a quote is missing"
                plain <- plain + close - at - 1L
                at <- close
              } else if (ch %in% c("\\", "_", "*")) {
                if (at == size) wrong <- paste0("a character is missing after ", ch)
                if (ch != "*") plain <- plain + 1L
                at <- at + 1L
              } else if (ch == " ") {
                plain <- plain + 1L
              } else if (ch == "[") {
                close <- at + 1L
                while (close <= size && chars[close] != "]") close <- close + 1L
                if (close > size) {
                  wrong <- "']' is missing"
                } else if (close == at + 1L) {
                  wrong <- "empty brackets"
                } else if (chars[at + 1L] %in% c("<", ">", "=")) {
                  if (section %in% with_cond) wrong <- "a section has two conditions"
                  if (section > 2L) wrong <- "only the first two sections can have a condition"
                  with_cond <- c(with_cond, section)
                }
                at <- close
              } else if (ch == ";") {
                section <- section + 1L
              } else if (ch == "@") {
                with_at <- c(with_at, section)
              } else if (ch %in% c("0", "#", "?")) {
                with_digit <- c(with_digit, section)
              } else if (ch == "/") {
                slashes[section] <- slashes[section] + 1L
              } else if (grepl("[[:alpha:]]", ch)) {
                letters_in[section] <- letters_in[section] + 1L
              }
              if (plain > 125L && !nzchar(wrong)) wrong <- "it has more than 125 characters of text in a row"
              if (!ch %in% c("\"", "\\", "_", "*", " ")) plain <- 0L
              at <- at + 1L
            }
            if (!nzchar(wrong)) {
              if (section > 4L) {
                wrong <- "it has more than 4 sections"
              } else if (any(with_at < section)) {
                wrong <- "@ is only allowed in the last section"
              } else if (4L %in% with_digit) {
                wrong <- "the fourth section is for text and has no digits"
              } else if (any(with_at %in% with_digit)) {
                wrong <- "@ and digits do not go together"
              } else if (any(slashes > 1L & letters_in == 0L)) {
                wrong <- "a fraction has one slash"
              }
            }
            if (nzchar(wrong)) {
              arg_found <- c(arg_found, list(add(args[[2L]][[1L]]$pos, "format", paste0("not a valid format code: ", wrong))))
            }
          }

          # a function passed as a value, in the storage format
          if (storage) {
            slots <- integer(0)
            if (fn %in% names(eta_slot)) {
              slot <- eta_slot[[fn]]
              if (slot == 0L && count >= 2L) slot <- count
              if (slot > 0L && slot <= count) slots <- slot
            } else if (fn %in% c("HSTACK", "VSTACK") && length(frames) > 0L) {
              up <- frames[[length(frames)]]
              if (up$fn %in% c("GROUPBY", "PIVOTBY") && up$seps + 1L == eta_slot[[up$fn]]) slots <- seq_len(count)
            }
            for (slot in slots) {
              arg <- args[[slot]]
              if (length(arg) == 1L && arg[[1L]]$type == TOKEN_TYPES$IDENT && toupper(arg[[1L]]$val) %in% worksheet_fns) {
                arg_found <- c(arg_found, list(add(arg[[1L]]$pos, "eta", paste0(
                  "function ", arg[[1L]]$val, " passed as a value needs the _xleta. prefix"
                ))))
              }
            }
          }
        }
      }
    }

    prev <- if (kind == "postfix") "operand" else kind
    prev_val <- val
    prev_pos <- pos
  }

  if (prev %in% c("operator", "prefix")) {
    found <- c(found, list(add(prev_pos, "syntax", paste0("missing operand after '", prev_val, "'"))))
  } else if (prev == "sep" && length(frames) == 0L) {
    found <- c(found, list(add(prev_pos, "syntax", paste0("missing operand after '", prev_val, "'"))))
  }
  # an unclosed quote, '{' or '[' swallows the rest of the formula, so the
  # round brackets are not reported in this case
  swallowed <- any(vapply(found, function(x) x$type == "quote" || x$message == "missing '}'", logical(1)))
  if (!swallowed) {
    for (pos in squares) {
      found <- c(found, list(add(pos, "bracket", "missing ']'")))
      broken <- TRUE
    }
    if (length(squares) == 0L) {
      for (frame in frames) {
        found <- c(found, list(add(frame$pos, "bracket", "missing ')'")))
        broken <- TRUE
      }
    }
  }

  if (!broken) found <- c(found, arg_found)
  if (length(found) == 0L) return(found)
  found[order(vapply(found, function(x) x$position, integer(1)))]
}

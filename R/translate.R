# R/translate.R
# Core translation functions.
#
# Key OOXML namespace rules:
#   1. _xlfn.       : future functions (post-2010)
#   2. _xlfn._xlws. : worksheet-scope dynamic arrays (FILTER, SORT)
#   3. _xlpm.       : LAMBDA / LET parameter and variable names
#   4. _xlfn.ANCHORARRAY(ref) : spilled range operator  ref#
#   5. _xlfn.SINGLE(ref)      : implicit intersection   @ref
#
# Separator handling:
#   OOXML storage always uses "," as the argument separator.
#   Localised front-ends (e.g. German) use ";" because "," is the decimal
#   separator. to_xml() accepts the local separator and normalises to ","
#   in output. from_xml() reads "," and emits the local separator when
#   locale is set.
#
# Case rules:
#   - FUNC tokens (function names) are always uppercased — they live in the
#     registry and OOXML requires uppercase names.
#   - IDENT tokens (LAMBDA params, LET variable names, named ranges) preserve
#     their original case. _xlpm. names are case-preserving.
#     e.g. =LAMBDA(number, number+1)  ->  _xlfn.LAMBDA(_xlpm.number, _xlpm.number+1)
#
# LAMBDA / LET scoping:
#   Both functions bind named identifiers that must receive _xlpm. prefixes.
#   We track open LAMBDA/LET scopes as a stack. Each entry records:
#     depth  : paren depth relative to the function call opening paren
#     params : character vector of bound names (original case) seen so far
#   Any IDENT seen at depth == 1 inside a LAMBDA or LET is registered as a
#   bound name. Once registered, the name is recognised anywhere in the same
#   scope including inside nested calls in the body.


#' Convert a user-facing formula to OOXML storage format
#'
#' @param formula Character scalar or vector. Formula(s), with or without `=`.
#' @param locale  Two-letter locale code (`"de"`, `"fr"`, …) or NULL.
#'   When set, localised function names are translated to English and the
#'   locale argument separator (`;` for many European locales) is accepted.
#'   Decimal commas, `TRUE` and `FALSE`, errors (de, es, fr, it, nl) and array
#'   constants such as `{1,5\2;3\4}` are translated as well. A comma
#'   between arguments is accepted too if the formula has no `;`: `1,2` is a
#'   number unless another comma of the formula cannot be a decimal mark.
#' @param dec Decimal mark of the numbers in the formula, `"."` or `","`. NULL
#'   takes the one of the language. The decimal mark depends on the system, not
#'   on the language of the function names: use `dec = ","` for English
#'   formulas such as `=SUM(1,5;2)`. With a decimal comma arguments are
#'   separated by `;`.
#' @param warn_unknown Logical; warn for unknown function names (default TRUE).
#'
#' @return Character scalar or vector: OOXML formula(s) starting with `=`.
#' @export
#' @examples
#' to_xml("=SEQUENCE(10)")
#' to_xml("=LAMBDA(temp, (5/9) * (temp-32))(100)")
#' to_xml("=FILTER(A1:A10, B1:B10 > 5)")
#' to_xml("=SUM(A1#)")
#' to_xml("=LET(tc,(B2-32)*5/9,rh,0.6,tc*ATAN(0.151977*(rh*100+8.313659)^0.5))")
#' to_xml("=SUM(1,5;2)", dec = ",")
#' \dontrun{to_xml("=SUMMEWENN(A1:A10;\"x\";B1:B10)", locale = "de")}
#' to_xml(c("=SUM(A1:A10)", "=SEQUENCE(5)", "=FILTER(A1:A10, B1:B10 > 0)"))
to_xml <- function(formula, locale = NULL, warn_unknown = TRUE, dec = NULL) {
  stopifnot(is.character(formula), is.null(dec) || dec %in% c(".", ","))

  local_sep <- .get_sep(locale, dec)

  vapply(formula, function(f) {
    if (is.na(f) || !nzchar(f)) return(f)

    tokens <- .tokenise(f, sep = local_sep)
    if (!is.null(locale) || local_sep == ";") tokens <- .constants_to_xml(tokens, locale, local_sep)
    tokens <- .merge_trim_refs(tokens)
    out    <- .transform_to_xml(tokens, locale = locale,
                                warn_unknown = warn_unknown, local_sep = local_sep)
    # OOXML always stores "," regardless of locale
    .detokenise(out, prefix_eq = TRUE)
  }, character(1), USE.NAMES = FALSE)
}


#' Convert an OOXML storage formula to user-facing format
#'
#' @param formula Character scalar or vector. OOXML formula(s), with or without `=`.
#' @param locale  Two-letter locale code or NULL. When set, function names are
#'   translated to the target locale and the locale separator and decimal mark
#'   are used in output. With a decimal comma the columns of an array constant
#'   are separated by a backslash, in de and fr by a dot.
#' @param dec Decimal mark in the output, `"."` or `","`. NULL takes the one of
#'   the language. `dec = ","` gives English formulas with a decimal comma and
#'   `;` between arguments.
#'
#' @return Character scalar or vector: user-facing formula(s) starting with `=`.
#' @export
#' @examples
#' from_xml("=_xlfn.SEQUENCE(10)")
#' from_xml("=_xlfn.LAMBDA(_xlpm.temp, (5/9) * (_xlpm.temp-32))(100)")
#' from_xml("=_xlfn._xlws.FILTER(A1:A10,B1:B10>5)")
#' from_xml("=SUM(_xlfn.ANCHORARRAY(A1))")
#' from_xml("=SUM(1.5,2)", dec = ",")
#' \dontrun{from_xml("=_xlfn.SEQUENCE(10)", locale = "de")}
#' from_xml(c("=_xlfn.SEQUENCE(5)", "=SUM(_xlfn.ANCHORARRAY(A1))"))
from_xml <- function(formula, locale = NULL, dec = NULL) {
  stopifnot(is.character(formula), is.null(dec) || dec %in% c(".", ","))

  local_sep <- .get_sep(locale, dec)

  vapply(formula, function(f) {
    if (is.na(f) || !nzchar(f)) return(f)

    # OOXML storage is always comma-separated
    tokens <- .tokenise(f, sep = ",")
    if (!is.null(locale) || local_sep == ";") tokens <- .constants_from_xml(tokens, locale, local_sep)
    out    <- .transform_from_xml(tokens, locale = locale,
                                  local_sep = local_sep)
    .detokenise(out, prefix_eq = TRUE)
  }, character(1), USE.NAMES = FALSE)
}


# ── Constants of a language ─────────────────────────────────────────────────

# Decimal marks, TRUE and FALSE, errors and the columns of an array constant
# are stored in the English form.
.constants_to_xml <- function(tokens, locale, local_sep) {
  errors <- if (!is.null(locale)) .spaghetti_env$ERRORS[[tolower(substring(locale, 1L, 2L))]]
  for (k in seq_along(tokens)) {
    val <- tokens[[k]]$val
    if (tokens[[k]]$type == TOKEN_TYPES$IDENT) {
      # looked up only if the terminology is there, a name does not need it
      if (has_terminology()) {
        en <- toupper(.locale_to_english(val, locale))
        if (en %in% c("TRUE", "FALSE")) tokens[[k]]$val <- en
      }
    } else if (tokens[[k]]$type == TOKEN_TYPES$OTHER) {
      if (startsWith(val, "#")) {
        hit <- match(val, errors)
        if (!is.na(hit)) tokens[[k]]$val <- names(errors)[hit]
      } else if (local_sep == ";" && grepl("^[0-9]*,[0-9]", val)) {
        val <- sub(",", ".", val, fixed = TRUE)
        tokens[[k]]$val <- if (startsWith(val, ".")) paste0("0", val) else val
      } else if (startsWith(val, "{")) {
        tokens[[k]]$val <- .array_to_xml(val, locale, local_sep)
      }
    }
  }
  tokens
}

.constants_from_xml <- function(tokens, locale, local_sep) {
  errors <- if (!is.null(locale)) .spaghetti_env$ERRORS[[tolower(substring(locale, 1L, 2L))]]
  for (k in seq_along(tokens)) {
    val <- tokens[[k]]$val
    if (tokens[[k]]$type == TOKEN_TYPES$IDENT && toupper(val) %in% c("TRUE", "FALSE")) {
      if (has_terminology()) tokens[[k]]$val <- .english_to_locale(val, locale)
    } else if (tokens[[k]]$type == TOKEN_TYPES$OTHER) {
      if (val %in% names(errors)) {
        tokens[[k]]$val <- errors[[val]]
      } else if (startsWith(val, "{")) {
        tokens[[k]]$val <- .array_from_xml(val, locale, local_sep)
      } else if (local_sep == ";" && grepl("^[0-9]*[.][0-9]", val)) {
        val <- sub(".", ",", val, fixed = TRUE)
        tokens[[k]]$val <- if (startsWith(val, ",")) paste0("0", val) else val
      }
    }
  }
  tokens
}

# Split an array constant in its values and the characters between them. What
# is inside of a text does not separate.
.split_array <- function(val, seps) {
  chars  <- strsplit(substr(val, 2L, nchar(val) - 1L), "", fixed = TRUE)[[1L]]
  at     <- which(chars %in% seps & cumsum(chars == "\"") %% 2L == 0L)
  from   <- c(1L, at + 1L)
  to     <- c(at - 1L, length(chars))
  values <- character(length(from))
  for (k in seq_along(from)) if (from[k] <= to[k]) values[k] <- paste(chars[from[k]:to[k]], collapse = "")
  list(values = values, seps = chars[at])
}

# {1,5\2;3\4} is stored as {1.5,2;3,4}. The columns are separated by a
# backslash or a dot, see ARRAY_DOT_LOCALES. An array that is written with the
# separators of the storage format is accepted as well: one with a comma that
# is not a decimal mark, or with rows of different length otherwise.
.array_to_xml <- function(val, locale, local_sep) {
  if (!endsWith(val, "}")) return(val)
  parts <- .split_array(val, c(",", ";"))
  if (local_sep == ";") {
    dot    <- !is.null(locale) && tolower(substring(locale, 1L, 2L)) %in% .spaghetti_env$ARRAY_DOT_LOCALES
    local  <- .split_array(val, c(";", "\\", if (dot) "."))
    values <- trimws(local$values)
    row    <- cumsum(c(0L, local$seps == ";"))
    number <- "^[+-]?([0-9]+(,[0-9]*)?|,[0-9]+)([eE][+-]?[0-9]+)?$"
    fine   <- grepl(number, values) | startsWith(values, "\"") | !grepl("[.,]", values)
    if (all(fine) && length(unique(table(row))) == 1L) {
      parts     <- local
      is_number <- grepl(number, values)
      parts$values[is_number] <- sub("^([+-]?)[.]", "\\10.", sub(",", ".", parts$values[is_number], fixed = TRUE))
      parts$seps[parts$seps != ";"] <- ","
    }
  }
  constants <- lapply(trimws(parts$values), function(v) {
    list(type = if (!grepl("^[-+0-9.,\"#]", v)) TOKEN_TYPES$IDENT else TOKEN_TYPES$OTHER, val = v)
  })
  same <- vapply(constants, `[[`, "", "val")
  new  <- vapply(.constants_to_xml(constants, locale, ","), `[[`, "", "val")
  parts$values[new != same] <- new[new != same]
  paste0("{", paste0(parts$values, c(parts$seps, ""), collapse = ""), "}")
}

.array_from_xml <- function(val, locale, local_sep) {
  if (!endsWith(val, "}")) return(val)
  parts <- .split_array(val, c(",", ";"))
  constants <- lapply(trimws(parts$values), function(v) {
    list(type = if (!grepl("^[-+0-9.,\"#]", v)) TOKEN_TYPES$IDENT else TOKEN_TYPES$OTHER, val = sub("^[+-]", "", v))
  })
  same <- vapply(constants, `[[`, "", "val")
  new  <- vapply(.constants_from_xml(constants, locale, local_sep), `[[`, "", "val")
  sign <- ifelse(grepl("^\\s*-", parts$values), "-", "")
  parts$values[new != same] <- paste0(sign, new)[new != same]
  if (local_sep == ";") {
    dot <- !is.null(locale) && tolower(substring(locale, 1L, 2L)) %in% .spaghetti_env$ARRAY_DOT_LOCALES
    parts$seps[parts$seps == ","] <- if (dot) "." else "\\"
  }
  paste0("{", paste0(parts$values, c(parts$seps, ""), collapse = ""), "}")
}


# ── Internal transformation: user-facing → OOXML ────────────────────────────

#' @keywords internal
.transform_to_xml <- function(tokens, locale, warn_unknown, local_sep = .get_sep(locale)) {
  n   <- length(tokens)
  out <- vector("list", n)
  out_n <- 0L
  i   <- 1L
  seps <- unique(c(",", local_sep))

  push <- function(tok) {
    out_n <<- out_n + 1L
    if (out_n > length(out)) length(out) <<- length(out) * 2L
    out[[out_n]] <<- tok
  }

  # Absolute paren depth of the *input* token stream we've consumed so far.
  paren_depth <- 0L

  # Pending closures for `@FUNC(...)` -> `_xlfn.SINGLE(FUNC(...))`.
  # Each entry is the paren_depth at which the matching extra ')' should fire
  # (i.e. the depth the input was at when we saw `@`).
  pending_singles <- integer(0)

  # Scope stack for LAMBDA and LET.
  # Each entry: list(depth = int, params = char_vec)
  # depth  : paren nesting relative to the opening '(' of this call
  # params : original-case names of all bound identifiers seen so far
  lambda_scope <- list()

  # Stack of open parentheses with the function they belong to and the
  # current argument number, used to find arguments that take a function.
  calls <- list()
  pending_fn <- NA_character_
  eta_slot <- c(BYROW = 2L, BYCOL = 2L, REDUCE = 3L, SCAN = 3L, MAKEARRAY = 3L,
                GROUPBY = 3L, PIVOTBY = 4L, MAP = NA_integer_)
  worksheet_fns <- .spaghetti_env$WORKSHEET
  bound_name <- function(nm) {
    for (sc in lambda_scope) if (toupper(nm) %in% toupper(sc$params)) return(TRUE)
    FALSE
  }

  # Is a name of LET bound to a LAMBDA? Only then a call of it hides a
  # worksheet function that is spelled the same: LET(max, 3, MAX(1, max)) calls
  # the function.
  bound_lambda <- function(nm) {
    for (sc in rev(lambda_scope)) if (toupper(nm) %in% toupper(sc$params)) return(toupper(nm) %in% toupper(sc$lambdas))
    FALSE
  }

  # Peek the value of the next token, or "" if none.
  next_val <- function() if (i + 1L <= n) tokens[[i + 1L]]$val else ""
  # next_type <- function() if (i + 1L <= n) tokens[[i + 1L]]$type else ""

  # Helpers for skipping whitespace OTHER tokens around operators that
  # bind to a ref. Excel/spreadsheet UIs are tolerant of spaces like
  # `A1 #` and `@ A1` — these should bind as if there was no space.
  is_ws <- function(tok) {
    tok$type == TOKEN_TYPES$OTHER && grepl("^\\s+$", tok$val, perl = TRUE)
  }
  # Index of the next non-whitespace token in `tokens` starting from k,
  # or NA if none.
  skip_ws_forward <- function(k) {
    while (k <= n && is_ws(tokens[[k]])) k <- k + 1L
    if (k > n) NA_integer_ else k
  }
  # Index of the last non-whitespace token in `out` ending at out_n,
  # or NA if none.
  skip_ws_backward_out <- function() {
    k <- out_n
    while (k >= 1L && is_ws(out[[k]])) k <- k - 1L
    if (k < 1L) NA_integer_ else k
  }

  while (i <= n) {
    tok <- tokens[[i]]
    # input1 looks like a cell, but there is no such column
    if (tok$type == TOKEN_TYPES$REF && .beyond_last_cell(tok$val)) tok$type <- TOKEN_TYPES$IDENT

    # ── String literals pass through, long ones in pieces ───────────────
    if (tok$type == TOKEN_TYPES$STRING) {
      tok$val <- .split_long_text(tok$val)
      push(tok)
      i <- i + 1L
      next
    }

    # ── Implicit intersection @ ─────────────────────────────────────────
    if (tok$type == TOKEN_TYPES$IMPLICIT) {
      # Find the next significant token, skipping any whitespace between
      # @ and its target.
      k <- skip_ws_forward(i + 1L)
      tgt_type <- if (is.na(k)) "" else tokens[[k]]$type

      # @FUNC(...) -> _xlfn.SINGLE(FUNC(...))
      if (tgt_type == TOKEN_TYPES$FUNC) {
        push(list(type = TOKEN_TYPES$OTHER, val = "_xlfn.SINGLE("))
        pending_singles <- c(pending_singles, paren_depth)
        i <- k
        next
      }
      # @A:A and @1:3 -> _xlfn.SINGLE(A:A), whole columns and rows are three
      # tokens
      if (!is.na(k) && k + 2L <= n && tokens[[k + 1L]]$val == ":") {
        ends <- c(tokens[[k]]$val, tokens[[k + 2L]]$val)
        if (all(grepl("^[$]?[A-Za-z]{1,3}$", ends)) || all(grepl("^[$]?[0-9]+$", ends))) {
          push(list(type = TOKEN_TYPES$OTHER,
                    val  = paste0("_xlfn.SINGLE(", ends[1L], ":", ends[2L], ")")))
          i <- k + 3L
          next
        }
      }
      # @ref -> _xlfn.SINGLE(ref). REF tokens already cover Sheet!A1,
      # 'My Sheet'!A1, A1:B10, $A$1, etc. as a single token.
      # The same for a name; one of LAMBDA or LET has its prefix.
      if (tgt_type %in% c(TOKEN_TYPES$REF, TOKEN_TYPES$IDENT)) {
        ref_val <- tokens[[k]]$val
        if (tgt_type == TOKEN_TYPES$IDENT) {
          ref_val <- .strip_prefix(ref_val)
          if (bound_name(ref_val)) ref_val <- paste0("_xlpm.", ref_val)
        }
        # @A1# -> _xlfn.SINGLE(_xlfn.ANCHORARRAY(A1))
        hash <- skip_ws_forward(k + 1L)
        if (!is.na(hash) && tokens[[hash]]$type == TOKEN_TYPES$ANCHOR) {
          ref_val <- paste0("_xlfn.ANCHORARRAY(", ref_val, ")")
          k <- hash
        }
        push(list(type = TOKEN_TYPES$OTHER,
                  val  = paste0("_xlfn.SINGLE(", ref_val, ")")))
        i <- k + 1L
        next
      }
      # @(...) -> _xlfn.SINGLE(...), the brackets are those of the call
      if (!is.na(k) && tokens[[k]]$val == "(") {
        push(list(type = TOKEN_TYPES$OTHER, val = "_xlfn.SINGLE"))
        i <- k
        next
      }
      # @5, @"a" and @#REF! -> _xlfn.SINGLE(5) and so on
      if (tgt_type == TOKEN_TYPES$STRING ||
            (!is.na(k) && grepl("^#[A-Z]", tokens[[k]]$val)) ||
            (!is.na(k) && grepl("^([0-9]+[.]?[0-9]*|[.][0-9]+)([eE][+-]?[0-9]+)?$", tokens[[k]]$val))) {
        push(list(type = TOKEN_TYPES$OTHER,
                  val  = paste0("_xlfn.SINGLE(", .split_long_text(tokens[[k]]$val), ")")))
        i <- k + 1L
        next
      }
      # Standalone @ that we don't know how to wrap — emit verbatim
      push(tok)
      i <- i + 1L
      next
    }

    # ── FUNC token ───────────────────────────────────────────────────────
    if (tok$type == TOKEN_TYPES$FUNC && bound_name(.strip_prefix(tok$val)) &&
        (startsWith(tok$val, "_xlpm.") || bound_lambda(.strip_prefix(tok$val)) ||
           !(toupper(.locale_to_english(.strip_prefix(tok$val), locale)) %in% worksheet_fns))) {
      push(list(type = TOKEN_TYPES$FUNC, val = paste0("_xlpm.", .strip_prefix(tok$val))))
      pending_fn <- NA_character_
      i <- i + 1L
      next
    }

    if (tok$type == TOKEN_TYPES$FUNC) {
      fn_raw <- .strip_prefix(tok$val)
      fn_en  <- toupper(.locale_to_english(fn_raw, locale))
      tier   <- .prefix_for(fn_en)

      # A name that is not in any registry tier is a defined name (a named
      # LAMBDA) or a user-defined function: such calls are stored bare and
      # keep the spelling of the formula.
      known <- fn_en %in% .spaghetti_env$ALL_KNOWN
      # the trim references of a formula that is in storage format already
      if (fn_en %in% c("_TRO_ALL", "_TRO_LEADING", "_TRO_TRAILING")) {
        push(list(type = TOKEN_TYPES$FUNC, val = paste0("_xlfn.", fn_en)))
        pending_fn <- fn_en
        i <- i + 1L
        next
      }
      if (warn_unknown && !known) {
        .warn_unknown_fn(fn_en)
      }

      prefixed <- if (!known) fn_raw else switch(tier,
                         xlws   = paste0("_xlfn._xlws.", fn_en),
                         xlfn   = paste0("_xlfn.",       fn_en),
                         legacy = fn_en
      )

      push(list(type = TOKEN_TYPES$FUNC, val = prefixed))
      pending_fn <- fn_en

      # Both LAMBDA and LET bind identifier names that need _xlpm. prefixes.
      # Push a new scope entry; depth starts at 0 and becomes 1 when '(' fires.
      if (fn_en %in% c("LAMBDA", "LET")) {
        lambda_scope <- c(lambda_scope,
                          list(list(depth = 0L, params = character(0), lambdas = character(0))))
      }
      i <- i + 1L
      next
    }

    # ── IDENT: LAMBDA/LET parameter or variable name ─────────────────────
    if (tok$type == TOKEN_TYPES$IDENT) {
      raw_name <- .strip_prefix(tok$val)

      # Already registered as a bound name in some enclosing scope? Names
      # are not case sensitive.
      is_known_param <- bound_name(raw_name)

      # Register as a new bound name only if at depth==1 of the innermost
      # LAMBDA/LET *and* the next token is a separator, and for LET only in
      # the name slots (odd arguments):
      #   LAMBDA(x, y, body)  -> x,y followed by "," ; body never is
      #   LET(a, 1, b, 2, expr) -> a, b in slots 1 and 3; values never are
      top_call <- if (length(calls) > 0L) calls[[length(calls)]] else NULL
      if (length(lambda_scope) > 0L) {
        top_idx <- length(lambda_scope)
        name_slot <- !is.null(top_call) && (identical(top_call$fn, "LAMBDA") ||
                                               (identical(top_call$fn, "LET") && top_call$arg %% 2L == 1L))
        if (lambda_scope[[top_idx]]$depth == 1L && next_val() %in% seps && name_slot &&
            !(toupper(raw_name) %in% c("TRUE", "FALSE"))) {
          if (!(toupper(raw_name) %in% toupper(lambda_scope[[top_idx]]$params))) {
            lambda_scope[[top_idx]]$params <-
              c(lambda_scope[[top_idx]]$params, raw_name)
          }
          k_value <- skip_ws_forward(skip_ws_forward(i + 1L) + 1L)
          if (identical(top_call$fn, "LET") && !is.na(k_value) && tokens[[k_value]]$type == TOKEN_TYPES$FUNC &&
              identical(toupper(.locale_to_english(.strip_prefix(tokens[[k_value]]$val), locale)), "LAMBDA")) {
            lambda_scope[[top_idx]]$lambdas <- c(lambda_scope[[top_idx]]$lambdas, raw_name)
          }
          is_known_param <- TRUE
        }
      }

      # A function name given as a whole argument where a function is
      # expected (eta reduced lambda) is stored with the _xleta. prefix:
      # the function slot of the LAMBDA helpers and a function inside HSTACK
      # or VSTACK in the function slot of GROUPBY and PIVOTBY. A LET value
      # stays bare: it can just as well be a defined name.
      eta_fn <- NA_character_
      if (!is_known_param && !is.null(top_call) && !is.na(top_call$fn)) {
        k_next <- skip_ws_forward(i + 1L)
        v_next <- if (is.na(k_next)) "" else tokens[[k_next]]$val
        k_prev <- skip_ws_backward_out()
        v_prev <- if (is.na(k_prev)) "" else out[[k_prev]]$val
        whole <- v_prev %in% c("(", ",") && v_next %in% c(seps, ")")
        at_slot <- FALSE
        if (whole && top_call$fn %in% names(eta_slot)) {
          slot <- eta_slot[[top_call$fn]]
          at_slot <- if (is.na(slot)) top_call$arg >= 2L && v_next == ")" else top_call$arg == slot
        } else if (whole && top_call$fn %in% c("HSTACK", "VSTACK") && length(calls) > 1L) {
          up <- calls[[length(calls) - 1L]]
          at_slot <- !is.na(up$fn) && up$fn %in% c("GROUPBY", "PIVOTBY") &&
            up$arg == eta_slot[[up$fn]]
        }
        if (at_slot) {
          fn_en <- toupper(.locale_to_english(raw_name, locale))
          if (fn_en %in% worksheet_fns) eta_fn <- fn_en
        }
      }

      if (!is.na(eta_fn)) {
        push(list(type = TOKEN_TYPES$IDENT, val = paste0("_xleta.", eta_fn)))
      } else if (is_known_param) {
        push(list(type = TOKEN_TYPES$IDENT,
                  val  = paste0("_xlpm.", raw_name)))
      } else {
        push(list(type = TOKEN_TYPES$IDENT, val = raw_name))
      }
      i <- i + 1L
      next
    }

    # ── Anchor # → _xlfn.ANCHORARRAY(prev_ref) ──────────────────────────
    if (tok$type == TOKEN_TYPES$ANCHOR) {
      # Look back past any whitespace OTHER tokens (e.g. user typed
      # "A1 #" with a space).
      ref_idx <- skip_ws_backward_out()
      if (!is.na(ref_idx)) {
        last <- out[[ref_idx]]
        if (last$type %in% c(TOKEN_TYPES$REF, TOKEN_TYPES$IDENT) || endsWith(last$val, "#REF!")) {
          # Drop any whitespace tokens that sat between the REF and #.
          if (ref_idx < out_n) {
            # Keep only out[1..ref_idx]; the slot will be overwritten.
            out_n <- ref_idx
          }
          out[[out_n]] <- list(
            type = TOKEN_TYPES$OTHER,
            val  = paste0("_xlfn.ANCHORARRAY(", last$val, ")")
          )
        } else {
          # Fallback: pull a trailing cell-ref shape from the last token's
          # value (handles e.g. an IDENT that contained a ref-like suffix).
          m <- regmatches(last$val, regexpr("[$A-Za-z]+[$0-9]+$", last$val))
          if (length(m) == 1L && nchar(m) > 0L) {
            stripped <- substring(last$val, 1L, nchar(last$val) - nchar(m))
            if (ref_idx < out_n) out_n <- ref_idx
            if (nchar(stripped) > 0L) {
              out[[out_n]]$val <- stripped
              push(list(type = TOKEN_TYPES$OTHER,
                        val  = paste0("_xlfn.ANCHORARRAY(", m, ")")))
            } else {
              out[[out_n]] <- list(type = TOKEN_TYPES$OTHER,
                                   val  = paste0("_xlfn.ANCHORARRAY(", m, ")"))
            }
          } else {
            push(tok)
          }
        }
      } else {
        push(tok)
      }
      i <- i + 1L
      next
    }

    # ── OTHER: parens, operators, separators ────────────────────────────
    if (tok$type == TOKEN_TYPES$OTHER && tok$val == "[" && length(lambda_scope) > 0L &&
        lambda_scope[[length(lambda_scope)]]$depth == 1L && length(calls) > 0L &&
        identical(calls[[length(calls)]]$fn, "LAMBDA") && i + 3L <= n &&
        tokens[[i + 1L]]$type == TOKEN_TYPES$IDENT && tokens[[i + 2L]]$val == "]" &&
        tokens[[i + 3L]]$val %in% seps) {
      # [y] declares an optional LAMBDA parameter, stored as _xlop.y; its
      # uses take _xlpm. like any other parameter.
      opt <- tokens[[i + 1L]]$val
      top_idx <- length(lambda_scope)
      lambda_scope[[top_idx]]$params <- c(lambda_scope[[top_idx]]$params, opt)
      push(list(type = TOKEN_TYPES$IDENT, val = paste0("_xlop.", opt)))
      i <- i + 3L
      next
    }

    if (tok$type == TOKEN_TYPES$OTHER) {
      val <- tok$val
      if (val == "(") {
        lambda_scope <- .lambda_scope_open(lambda_scope)
        paren_depth  <- paren_depth + 1L
        calls <- c(calls, list(list(fn = pending_fn, depth = paren_depth, arg = 1L)))
        pending_fn <- NA_character_
      } else if (val == ")") {
        lambda_scope <- .lambda_scope_close(lambda_scope)
        if (length(calls) > 0L && calls[[length(calls)]]$depth == paren_depth) {
          calls <- calls[-length(calls)]
        }
        paren_depth  <- paren_depth - 1L
      }
      if (val %in% seps && length(calls) > 0L &&
          calls[[length(calls)]]$depth == paren_depth) {
        calls[[length(calls)]]$arg <- calls[[length(calls)]]$arg + 1L
      }
      # Normalise any separator token to "," for OOXML storage
      if (val %in% seps) {
        push(list(type = TOKEN_TYPES$OTHER, val = ","))
        i <- i + 1L
        next
      }
      push(tok)
      # If this ')' just closed a pending @FUNC SINGLE wrapper, emit an
      # extra ')' to close _xlfn.SINGLE.
      if (val == ")" && length(pending_singles) > 0L &&
          pending_singles[length(pending_singles)] == paren_depth) {
        pending_singles <- pending_singles[-length(pending_singles)]
        push(list(type = TOKEN_TYPES$OTHER, val = ")"))
      }
      i <- i + 1L
      next
    }

    push(tok)
    i <- i + 1L
  }

  if (out_n < length(out)) length(out) <- out_n
  out
}


# A text constant can have 255 characters in a file, a longer one is stored as
# _LONGTEXT() of its pieces. A doubled quote is one character of the text and
# stays in one piece. More than 4095 characters are not allowed, such a text is
# returned as it is and reported by check_formula().
#' @keywords internal
.split_long_text <- function(val) {
  if (nchar(val) <= 257L || !endsWith(val, "\"")) return(val)
  chars <- strsplit(substr(val, 2L, nchar(val) - 1L), "", fixed = TRUE)[[1L]]
  quote <- chars == "\""
  second <- quote & cumsum(quote) %% 2L == 0L
  place <- cumsum(!second)
  size <- max(place)
  if (size <= 255L || size > 4095L) return(val)
  pieces <- vapply(split(chars, (place - 1L) %/% 255L), paste, character(1), collapse = "")
  paste0("_xlfn._LONGTEXT(", paste0("\"", pieces, "\"", collapse = ","), ")")
}


# ── Internal transformation: OOXML → user-facing ────────────────────────────

#' @keywords internal
.transform_from_xml <- function(tokens, locale, local_sep = .get_sep(locale)) {
  n         <- length(tokens)
  out       <- vector("list", n)
  out_n     <- 0L
  i         <- 1L

  push <- function(tok) {
    out_n <<- out_n + 1L
    if (out_n > length(out)) length(out) <<- length(out) * 2L
    out[[out_n]] <<- tok
  }

  while (i <= n) {
    tok <- tokens[[i]]

    # String literals pass through
    if (tok$type == TOKEN_TYPES$STRING) {
      push(tok)
      i <- i + 1L
      next
    }

    # FUNC: strip prefix, handle ANCHORARRAY/SINGLE unwrapping, then localise
    if (tok$type == TOKEN_TYPES$FUNC && startsWith(tok$val, "_xlpm.")) {
      push(list(type = TOKEN_TYPES$FUNC, val = .strip_prefix(tok$val)))
      i <- i + 1L
      next
    }

    if (tok$type == TOKEN_TYPES$FUNC &&
        toupper(tok$val) %in% c("_XLFN._TRO_ALL", "_XLFN._TRO_LEADING", "_XLFN._TRO_TRAILING")) {
      # Trim references: A1.:.B5, A1.:B5 and A1:.B5 when the argument is a
      # range, otherwise the equivalent TRIMRANGE call.
      kind <- toupper(substring(tok$val, 12L))
      if (i + 3L <= n && tokens[[i + 1L]]$val == "(" && tokens[[i + 2L]]$type == TOKEN_TYPES$REF &&
          tokens[[i + 3L]]$val == ")" && grepl(":", tokens[[i + 2L]]$val, fixed = TRUE)) {
        rng <- tokens[[i + 2L]]$val
        at <- max(gregexpr(":", rng, fixed = TRUE)[[1L]])
        op <- switch(kind, ALL = ".:.", LEADING = ".:", TRAILING = ":.")
        push(list(type = TOKEN_TYPES$REF,
                  val = paste0(substr(rng, 1L, at - 1L), op, substring(rng, at + 1L))))
        i <- i + 4L
        next
      }
      code <- switch(kind, ALL = "3", LEADING = "1", TRAILING = "2")
      j <- i + 2L
      depth <- 1L
      while (j <= n && depth > 0L) {
        if (tokens[[j]]$val == "(") depth <- depth + 1L
        if (tokens[[j]]$val == ")") depth <- depth - 1L
        if (depth > 0L) j <- j + 1L
      }
      inner <- if (j - 1L >= i + 2L) .transform_from_xml(tokens[(i + 2L):(j - 1L)], locale = locale, local_sep = local_sep) else list()
      fn_trim <- if (!is.null(locale)) .english_to_locale("TRIMRANGE", locale) else "TRIMRANGE"
      push(list(type = TOKEN_TYPES$FUNC, val = fn_trim))
      push(list(type = TOKEN_TYPES$OTHER, val = "("))
      for (tk in inner) push(tk)
      push(list(type = TOKEN_TYPES$OTHER, val = paste0(local_sep, code, local_sep, code, ")")))
      i <- j + 1L
      next
    }

    if (tok$type == TOKEN_TYPES$FUNC) {
      fn_clean <- .strip_prefix(tok$val)
      fn_up    <- toupper(fn_clean)

      if (fn_up %in% c("_LONGTEXT", "LONGTEXT")) {
        # _xlfn._LONGTEXT("a","b") is the text constant "ab"; [MS-XLSX] 2.2.2
        # has it without the underscore
        j     <- i + 1L
        parts <- character(0)
        while (j <= n && tokens[[j]]$val != ")") {
          if (tokens[[j]]$type == TOKEN_TYPES$STRING) {
            parts <- c(parts, substr(tokens[[j]]$val, 2L, nchar(tokens[[j]]$val) - 1L))
          } else if (!grepl("^[(,[:space:]]*$", tokens[[j]]$val)) {
            break
          }
          j <- j + 1L
        }
        if (j <= n && tokens[[j]]$val == ")" && length(parts) > 1L) {
          push(list(type = TOKEN_TYPES$STRING, val = paste0("\"", paste(parts, collapse = ""), "\"")))
          i <- j + 1L
          next
        }
      }

      if (fn_up == "ANCHORARRAY" || fn_up == "SINGLE") {
        # Find the inner token range between matching parens.
        if (i + 1L <= n && tokens[[i + 1L]]$val == "(") {
          inner_start <- i + 2L
          j           <- inner_start
          depth       <- 1L
          while (j <= n && depth > 0L) {
            v <- tokens[[j]]$val
            if (v == "(") depth <- depth + 1L
            else if (v == ")") depth <- depth - 1L
            if (depth > 0L) j <- j + 1L
          }
          inner_end <- j - 1L

          # Recursively transform the inner tokens so nested prefixes get
          # stripped/localised correctly.
          inner_toks <- if (inner_start <= inner_end) {
            .transform_from_xml(tokens[inner_start:inner_end],
                                locale = locale, local_sep = local_sep)
          } else {
            list()
          }
          inner_val <- paste(vapply(inner_toks, `[[`, character(1), "val"),
                             collapse = "")
          # @ belongs to the operand behind it: a calculation keeps its
          # brackets, a single token, a call and a range of columns or rows
          # need none
          inner <- if (inner_start <= inner_end) tokens[inner_start:inner_end] else list()
          inner <- Filter(function(tk) !grepl("^\\s*$", tk$val, perl = TRUE), inner)
          size <- length(inner)
          plain <- size <= 1L || (size == 3L && inner[[2L]]$val == ":")
          if (!plain && inner[[1L]]$type == TOKEN_TYPES$FUNC) {
            level <- cumsum(vapply(inner, function(tk) (tk$val == "(") - (tk$val == ")"), 1L))
            plain <- which(level == 0L & seq_len(size) > 1L)[1L] == size
          }
          new_val <- if (fn_up == "ANCHORARRAY") {
            paste0(inner_val, "#")
          } else if (isTRUE(plain)) {
            paste0("@", inner_val)
          } else {
            paste0("@(", inner_val, ")")
          }
          push(list(type = TOKEN_TYPES$OTHER, val = new_val))
          i <- j + 1L
          next
        }
      }

      fn_out <- if (!is.null(locale)) .english_to_locale(fn_clean, locale) else fn_clean
      push(list(type = TOKEN_TYPES$FUNC, val = fn_out))
      i <- i + 1L
      next
    }

    # IDENT: strip _xlpm. prefix only. Do NOT localise — IDENT tokens are
    # user-bound names (LAMBDA params, LET variables, named ranges) that
    # happen to be valid identifiers; passing them through .english_to_locale
    # would mistranslate any name that collides with a function name.
    if (tok$type == TOKEN_TYPES$IDENT) {
      if (startsWith(tok$val, "_xleta.")) {
        fn_eta <- substring(tok$val, 8L)
        if (!is.null(locale)) fn_eta <- .english_to_locale(fn_eta, locale)
        push(list(type = TOKEN_TYPES$IDENT, val = fn_eta))
      } else if (startsWith(tok$val, "_xlop.")) {
        push(list(type = TOKEN_TYPES$IDENT, val = paste0("[", substring(tok$val, 7L), "]")))
      } else {
        push(list(type = TOKEN_TYPES$IDENT, val = .strip_prefix(tok$val)))
      }
      i <- i + 1L
      next
    }

    # Separator: swap stored "," to locale separator in output
    if (tok$type == TOKEN_TYPES$OTHER && tok$val == ",") {
      push(list(type = TOKEN_TYPES$OTHER, val = local_sep))
      i <- i + 1L
      next
    }

    push(tok)
    i <- i + 1L
  }

  if (out_n < length(out)) length(out) <- out_n
  out
}


# ── Trim references ─────────────────────────────────────────────────────────

#' Merge the tokens of a trim reference (A1:.B5, A1.:B5, A1.:.B5) into the
#' stored form _xlfn._TRO_TRAILING(A1:B5), _xlfn._TRO_LEADING(A1:B5) and
#' _xlfn._TRO_ALL(A1:B5).
#' @keywords internal
.merge_trim_refs <- function(tokens) {
  is_part <- function(v) grepl("^(.+!)?\\$?([A-Za-z]{1,3}\\$?[0-9]*|[0-9]+)$", v)
  out <- list()
  i <- 1L
  n <- length(tokens)
  while (i <= n) {
    tok <- tokens[[i]]
    # the dot behind $A$1 is a token of its own
    if (i + 3L <= n && tok$type == TOKEN_TYPES$REF && tokens[[i + 1L]]$val == "." && tokens[[i + 2L]]$val == ":") {
      tok$val <- paste0(tok$val, ".")
      i <- i + 1L
      tokens[[i]] <- tok
    }
    if (i + 2L <= n && tok$type != TOKEN_TYPES$STRING && tokens[[i + 1L]]$val == ":") {
      left <- tok$val
      lead_dot <- endsWith(left, ".")
      if (lead_dot) left <- substr(left, 1L, nchar(left) - 1L)
      k <- i + 2L
      right <- tokens[[k]]$val
      trail_dot <- FALSE
      if (right == "." && k + 1L <= n) {
        trail_dot <- TRUE
        k <- k + 1L
        right <- tokens[[k]]$val
      } else if (startsWith(right, ".")) {
        # .5 and .E5 are read as numbers, .E$5 and .EF5 as a number and a rest
        for (more in 0:3) {
          if (k + more > n) break
          joined <- substring(paste(vapply(tokens[k:(k + more)], function(t) t$val, ""), collapse = ""), 2L)
          if (is_part(joined)) {
            trail_dot <- TRUE
            right <- joined
            last <- k + more
          }
        }
        if (trail_dot) k <- last
      }
      if ((lead_dot || trail_dot) && is_part(left) && is_part(right)) {
        kind <- if (lead_dot && trail_dot) "ALL" else if (lead_dot) "LEADING" else "TRAILING"
        out[[length(out) + 1L]] <- list(type = TOKEN_TYPES$OTHER,
                                        val = paste0("_xlfn._TRO_", kind, "(", left, ":", right, ")"))
        i <- k + 1L
        next
      }
    }
    out[[length(out) + 1L]] <- tok
    i <- i + 1L
  }
  out
}


# Is it spelled like a cell, but beyond XFD1048576? Then it is a name.
#' @keywords internal
.beyond_last_cell <- function(val) {
  if (!grepl("^[A-Za-z]+[0-9]+$", val)) return(FALSE)
  letters_of <- toupper(sub("[0-9]+$", "", val))
  if (nchar(letters_of) > 3L || as.numeric(substring(val, nchar(letters_of) + 1L)) > 1048576) return(TRUE)
  nchar(letters_of) == 3L && sum((utf8ToInt(letters_of) - 64L) * c(676L, 26L, 1L)) > 16384L
}


# ── Scope helpers ────────────────────────────────────────────────────────────

#' Increase paren depth of the innermost LAMBDA/LET scope.
#' @keywords internal
.lambda_scope_open <- function(scope) {
  if (length(scope) == 0) return(scope)
  idx <- length(scope)
  scope[[idx]]$depth <- scope[[idx]]$depth + 1L
  scope
}

#' Decrease paren depth; pop the scope when depth reaches 0.
#' @keywords internal
.lambda_scope_close <- function(scope) {
  if (length(scope) == 0) return(scope)
  idx <- length(scope)
  scope[[idx]]$depth <- scope[[idx]]$depth - 1L
  if (scope[[idx]]$depth == 0L) scope <- scope[-idx]
  scope
}


# ── Separator helper ─────────────────────────────────────────────────────────

#' Return the formula argument separator for a given locale.
#'
#' Locales using "," as their decimal separator use ";" in formulas. The
#' list lives in `.spaghetti_env$SEMICOLON_LOCALES` (see R/aaa.R).
#'
#' @param locale Locale code or NULL.
#' @param dec Decimal mark or NULL for the one of the locale.
#' @return ";" or ","
#' @keywords internal
.get_sep <- function(locale, dec = NULL) {
  if (!is.null(dec)) return(if (dec == ",") ";" else ",")
  if (is.null(locale)) return(",")
  lang <- tolower(substring(locale, 1, 2))
  if (lang %in% .spaghetti_env$SEMICOLON_LOCALES) ";" else ","
}

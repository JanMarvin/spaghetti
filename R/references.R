# R/references.R
# Functions that work on the references of a formula.

#' Move the references of a formula
#'
#' Moves every relative reference by a number of rows and columns, as if the
#' formula was copied to another cell. Parts with `$`, texts, names, functions
#' and references to tables stay as they are.
#'
#' The function works on formulas in user-facing and in storage format. A
#' reference that is moved off the sheet becomes `#REF!`.
#'
#' `formula`, `rows` and `cols` are recycled to the same length, so a single
#' formula can be filled down with `rows = 0:9`.
#'
#' @param formula Character vector of formulas, with or without leading `=`.
#' @param rows,cols Integer vectors. Number of rows and columns to move,
#'   negative to move up or left.
#'
#' @return Character vector of formulas.
#' @seealso [formula_refs()]
#' @export
#' @examples
#' shift_formula("=A1*$B$1", rows = 1)
#' # fill down
#' shift_formula("=SUM(A2:C2)/D$1", rows = 0:3)
#' # fill to the right
#' shift_formula("=SUM(A$2:A$9)", cols = 0:2)
#' shift_formula("=A1+1", rows = -1)
shift_formula <- function(formula, rows = 0L, cols = 0L) {
  stopifnot(
    is.character(formula), is.numeric(rows), is.numeric(cols), !anyNA(rows), !anyNA(cols),
    all(rows == trunc(rows)), all(cols == trunc(cols))
  )
  size <- max(length(formula), length(rows), length(cols))
  if (min(length(formula), length(rows), length(cols)) == 0L) return(character(0))
  formula <- rep_len(formula, size)
  rows    <- rep_len(rows, size)
  cols    <- rep_len(cols, size)

  for (k in seq_len(size)) {
    f <- formula[k]
    if (is.na(f) || !nzchar(f)) next
    tokens <- .tokenise(f)
    # A1:.B5 and the like are several tokens, the storage format has one range
    trimmed <- length(.merge_trim_refs(tokens)) < length(tokens)
    if (trimmed) tokens <- .tokenise(to_xml(f, warn_unknown = FALSE))

    n <- length(tokens)
    i <- 1L
    while (i <= n) {
      val <- tokens[[i]]$val
      if (tokens[[i]]$type == TOKEN_TYPES$REF) {
        tokens[[i]]$val <- .shift_ref(val, rows[k], cols[k])
      } else if (.is_open_range(tokens, i)) {
        # A:B and 1:3
        tokens[[i]]$val <- .shift_ref(paste0(val, ":", tokens[[i + 2L]]$val), rows[k], cols[k])
        tokens[[i + 1L]]$val <- tokens[[i + 2L]]$val <- ""
        i <- i + 2L
      }
      i <- i + 1L
    }

    out <- .detokenise(tokens, prefix_eq = startsWith(f, "="))
    if (trimmed) {
      out <- from_xml(out)
      if (!startsWith(f, "=")) out <- substring(out, 2L)
    }
    formula[k] <- out
  }
  formula
}

#' List the references of a formula
#'
#' Finds the cells, ranges and tables that a formula refers to. References
#' that are created by a function, such as `INDIRECT()` or `OFFSET()`, and
#' defined names are not listed.
#'
#' @param formula Character vector of formulas, with or without leading `=`,
#'   in user-facing or in storage format.
#'
#' @return A data frame with one row per reference:
#'   * `formula`: the formula.
#'   * `position`: position of the reference in `formula` in characters.
#'   * `ref`: the reference as written, including the sheet.
#'   * `workbook`, `sheet`: file and sheet, without quotes. `NA` if the
#'     reference has none. Linked files are often stored as a number.
#'   * `area`: the reference without workbook, sheet and `$`. For a table it
#'     includes the name of the table.
#'   * `type`: `"cell"`, `"range"`, `"column"`, `"row"`, `"table"`, or
#'     `"other"` for a deleted cell (`Sheet1!#REF!`) and for a text such as
#'     `SALES2024` that is beyond the last cell and can only be a name.
#' @seealso [shift_formula()]
#' @export
#' @examples
#' formula_refs("=SUM(A1:B5)*$C$1+Sheet2!D4")
#' formula_refs(c("=VLOOKUP(A1,'My Sheet'!B:D,2,0)", "=SUM(Table1[Sales])"))
formula_refs <- function(formula) {
  stopifnot(is.character(formula))
  found <- list()

  for (f in formula) {
    if (is.na(f) || !nzchar(f)) next
    tokens <- .tokenise(f)
    start  <- .token_position(f, tokens)$start

    i <- 1L
    while (i <= length(tokens)) {
      ref  <- tokens[[i]]$val
      open <- .is_open_range(tokens, i)
      if (open) ref <- paste0(ref, ":", tokens[[i + 2L]]$val)
      if (open || tokens[[i]]$type == TOKEN_TYPES$REF) {
        area <- .split_ref(ref)
        type <- "table"
        if (!grepl("[", area$area, fixed = TRUE)) {
          ends <- .parse_area(area$area)
          type <- if (!is.null(ends)) ends$type else if (grepl("!", area$area, fixed = TRUE)) "range" else "other"
          area$area <- gsub("$", "", area$area, fixed = TRUE)
        }
        workbook <- sheet <- NA_character_
        if (nzchar(area$prefix)) {
          sheet <- substr(area$prefix, 1L, nchar(area$prefix) - 1L)
          if (startsWith(sheet, "'")) {
            sheet <- gsub("''", "'", substr(sheet, 2L, nchar(sheet) - 1L), fixed = TRUE)
          }
          if (grepl("]", sheet, fixed = TRUE)) {
            workbook <- sub("\\].*$", "", sub("^[^[]*\\[", "", sheet))
            sheet    <- sub("^.*\\]", "", sheet)
          }
        }
        found[[length(found) + 1L]] <- data.frame(
          formula = f, position = start[i], ref = ref, workbook = workbook,
          sheet = sheet, area = area$area, type = type, stringsAsFactors = FALSE
        )
      }
      i <- i + if (open) 3L else 1L
    }
  }

  if (length(found) == 0L) {
    return(data.frame(
      formula = character(0), position = integer(0), ref = character(0),
      workbook = character(0), sheet = character(0), area = character(0),
      type = character(0), stringsAsFactors = FALSE
    ))
  }
  do.call(rbind, found)
}

# A:B and 1:3 without a sheet are three tokens. TRUE if one starts at `i`.
.is_open_range <- function(tokens, i) {
  if (i + 2L > length(tokens) || tokens[[i + 1L]]$val != ":") return(FALSE)
  if (tokens[[i]]$type == TOKEN_TYPES$REF || tokens[[i + 2L]]$type == TOKEN_TYPES$REF) return(FALSE)
  area <- .parse_area(paste0(tokens[[i]]$val, ":", tokens[[i + 2L]]$val))
  !is.null(area)
}

# Split a reference in the part up to the "!" and the rest. A "!" in the
# column name of a table is not one of a sheet.
.split_ref <- function(ref) {
  at <- 0L
  if (startsWith(ref, "'")) {
    close <- gregexpr("'!", ref, fixed = TRUE)[[1L]]
    at <- close[1L] + 1L
  } else {
    at <- regexpr("^(\\[[^]]*\\])?('([^']|'')*'|[^[!]*)!", ref)
    at <- if (at == 1L) attr(at, "match.length") else 0L
  }
  list(prefix = substr(ref, 1L, at), area = substring(ref, at + 1L))
}

# Columns and rows of an area such as A1, $A$1:B5, A:B or 1:3. NULL if it is
# none or if it is beyond the last cell, XFD1048576.
.parse_area <- function(area) {
  parts <- strsplit(area, ":", fixed = TRUE)[[1L]]
  if (!length(parts) %in% 1:2 || !all(grepl("^[$]?([A-Za-z]{1,3}([$]?[0-9]{1,7})?|[0-9]{1,7})$", parts))) return(NULL)

  col <- row <- rep(NA_real_, length(parts))
  abs_col <- abs_row <- logical(length(parts))
  for (j in seq_along(parts)) {
    letters_in <- gsub("[^A-Za-z]", "", parts[j])
    digits     <- gsub("[^0-9]", "", parts[j])
    if (nzchar(letters_in)) {
      col[j] <- 0
      for (ch in utf8ToInt(toupper(letters_in))) col[j] <- col[j] * 26 + ch - 64
      abs_col[j] <- startsWith(parts[j], "$")
    }
    if (nzchar(digits)) {
      row[j] <- as.numeric(digits)
      abs_row[j] <- grepl("$", sub("^[$][A-Za-z]", "", parts[j]), fixed = TRUE)
    }
  }
  if (any(col > 16384, row > 1048576, row < 1, na.rm = TRUE)) return(NULL)

  shape <- paste(is.na(col), is.na(row))
  if (length(unique(shape)) > 1L) return(NULL)
  if (length(parts) == 1L && (anyNA(col) || anyNA(row))) return(NULL)
  type <- if (anyNA(row)) "column" else if (anyNA(col)) "row" else if (length(parts) == 2L) "range" else "cell"
  list(type = type, col = col, row = row, abs_col = abs_col, abs_row = abs_row)
}

# Move a single reference. A name or a table is returned as it is.
.shift_ref <- function(ref, rows, cols) {
  split <- .split_ref(ref)
  # Sheet1!A1:Sheet1!B2 has a sheet on both ends
  at <- regexpr("^[$A-Za-z0-9]+:.*!", split$area)
  if (at == 1L) {
    colon <- regexpr(":", split$area, fixed = TRUE)
    first <- paste0(split$prefix, substr(split$area, 1L, colon - 1L))
    return(paste0(.shift_ref(first, rows, cols), ":", .shift_ref(substring(split$area, colon + 1L), rows, cols)))
  }
  area <- .parse_area(split$area)
  if (is.null(area)) return(ref)

  col <- area$col + ifelse(area$abs_col, 0, cols)
  row <- area$row + ifelse(area$abs_row, 0, rows)
  if (any(col < 1, col > 16384, row < 1, row > 1048576, na.rm = TRUE)) return(paste0(split$prefix, "#REF!"))

  # a relative end can pass an absolute one, a range starts at the top left
  abs_col <- area$abs_col
  abs_row <- area$abs_row
  if (length(col) == 2L && !anyNA(col) && col[1L] > col[2L]) {
    col <- rev(col)
    abs_col <- rev(abs_col)
  }
  if (length(row) == 2L && !anyNA(row) && row[1L] > row[2L]) {
    row <- rev(row)
    abs_row <- rev(abs_row)
  }

  parts <- character(length(col))
  for (j in seq_along(parts)) {
    letters_in <- ""
    left <- if (is.na(col[j])) 0 else col[j]
    while (left > 0) {
      letters_in <- paste0(LETTERS[(left - 1) %% 26 + 1], letters_in)
      left <- (left - 1) %/% 26
    }
    parts[j] <- paste0(
      if (abs_col[j]) "$", letters_in,
      if (abs_row[j]) "$", if (!is.na(row[j])) format(row[j], scientific = FALSE)
    )
  }
  paste0(split$prefix, paste(parts, collapse = ":"))
}

# Start and end of every token in the formula, in characters. The lexer drops
# spaces around the colon of a range.
.token_position <- function(formula, tokens) {
  chars <- strsplit(formula, "", fixed = TRUE)[[1L]]
  start <- end <- integer(length(tokens))
  at <- if (startsWith(formula, "=")) 2L else 1L
  for (k in seq_along(tokens)) {
    val <- strsplit(tokens[[k]]$val, "", fixed = TRUE)[[1L]]
    for (j in seq_along(val)) {
      while (at < length(chars) && chars[at] != val[j]) at <- at + 1L
      if (j == 1L) start[k] <- at
      end[k] <- at
      at <- at + 1L
    }
  }
  list(start = start, end = end)
}

library(testthat)

# ── 1. Legacy functions: no prefix ──────────────────────────────────────────
test_that("legacy functions get no prefix", {
  expect_equal(to_xml("=SUM(A1:A10)"),       "=SUM(A1:A10)")
  expect_equal(to_xml("=VLOOKUP(A1,B:C,2)"), "=VLOOKUP(A1,B:C,2)")
  expect_equal(to_xml("=IF(A1>0,1,0)"),      "=IF(A1>0,1,0)")
  expect_equal(to_xml("=AVERAGE(A1:A5)"),    "=AVERAGE(A1:A5)")
  expect_equal(to_xml("=IFERROR(A1,0)"),     "=IFERROR(A1,0)")
})

# ── 2. Future functions: _xlfn. prefix ──────────────────────────────────────
test_that("future functions get _xlfn. prefix", {
  expect_equal(to_xml("=SEQUENCE(10)"),    "=_xlfn.SEQUENCE(10)")
  expect_equal(to_xml("=UNIQUE(A1:A10)"), "=_xlfn.UNIQUE(A1:A10)")
  expect_equal(to_xml("=XLOOKUP(A1,B:B,C:C)"), "=_xlfn.XLOOKUP(A1,B:B,C:C)")
  expect_equal(to_xml("=XMATCH(A1,B:B)"), "=_xlfn.XMATCH(A1,B:B)")
  expect_equal(to_xml("=RANDARRAY(5,2)"), "=_xlfn.RANDARRAY(5,2)")
  expect_equal(to_xml("=LET(X,1,X)"),    "=_xlfn.LET(_xlpm.X,1,_xlpm.X)")
})

# ── 3. Web-service functions: _xlfn._xlws. prefix ───────────────────────────
test_that("FILTER and SORT get _xlfn._xlws. prefix", {
  expect_equal(to_xml("=FILTER(A1:A10,B1:B10>5)"),
               "=_xlfn._xlws.FILTER(A1:A10,B1:B10>5)")
  expect_equal(to_xml("=SORT(A1:A10)"),
               "=_xlfn._xlws.SORT(A1:A10)")
})

# ── 4. LAMBDA with _xlpm. parameter prefixes ────────────────────────────────
test_that("LAMBDA parameters receive _xlpm. prefix", {
  result <- to_xml("=LAMBDA(temp, (5/9) * (temp-32))(100)")
  expect_match(result, "_xlfn.LAMBDA", fixed = TRUE)
  expect_match(result, "_xlpm.temp",  fixed = TRUE)
})

test_that("LAMBDA with multiple parameters", {
  result <- to_xml("=LAMBDA(x, y, x + y)(1, 2)")
  expect_match(result, "_xlpm.x", fixed = TRUE)
  expect_match(result, "_xlpm.y", fixed = TRUE)
})

# ── 5. Spilled range operator # → ANCHORARRAY ───────────────────────────────
test_that("spill operator # wraps in ANCHORARRAY", {
  expect_equal(to_xml("=SUM(A1#)"),
               "=SUM(_xlfn.ANCHORARRAY(A1))")
  expect_equal(to_xml("=COUNTA(B2#)"),
               "=COUNTA(_xlfn.ANCHORARRAY(B2))")
})

# ── 6. Implicit intersection @ → SINGLE ─────────────────────────────────────
test_that("@ operator becomes SINGLE()", {
  result <- to_xml("=@A1:A10")
  expect_match(result, "_xlfn.SINGLE(A1:A10)", fixed = TRUE)
})

# ── 7. Nested future functions ───────────────────────────────────────────────
test_that("nested future functions all get prefixed", {
  result <- to_xml("=UNIQUE(SORT(A1:A10))")
  expect_match(result, "_xlfn.UNIQUE",           fixed = TRUE)
  expect_match(result, "_xlfn._xlws.SORT",       fixed = TRUE)
})

# ── 8. String literals are not modified ─────────────────────────────────────
test_that("string literals pass through unchanged", {
  result <- to_xml('=IF(A1="SEQUENCE",1,0)')
  expect_false(grepl("_xlfn.SEQUENCE", result, fixed = TRUE))
  expect_match(result, '"SEQUENCE"', fixed = TRUE)
})

test_that("escaped quotes in strings are preserved", {
  result <- to_xml('=IF(A1="He said ""hello""","yes","no")')
  expect_match(result, '""hello""', fixed = TRUE)
})

# ── 9. from_xml() reversal ───────────────────────────────────────────────────
test_that("from_xml strips _xlfn. prefix", {
  expect_equal(from_xml("=_xlfn.SEQUENCE(10)"), "=SEQUENCE(10)")
  expect_equal(from_xml("=_xlfn.UNIQUE(A1:A10)"), "=UNIQUE(A1:A10)")
})

test_that("from_xml strips _xlfn._xlws. prefix", {
  expect_equal(from_xml("=_xlfn._xlws.FILTER(A1:A10,B1:B10>5)"),
               "=FILTER(A1:A10,B1:B10>5)")
  expect_equal(from_xml("=_xlfn._xlws.SORT(A1:A10)"), "=SORT(A1:A10)")
})

test_that("from_xml strips _xlpm. prefix from LAMBDA params", {
  result <- from_xml("=_xlfn.LAMBDA(_xlpm.temp, (5/9) * (_xlpm.temp-32))(100)")
  expect_false(grepl("_xlpm.", result, fixed = TRUE))
  expect_false(grepl("_xlfn.", result, fixed = TRUE))
  expect_match(result, "LAMBDA", fixed = TRUE)
})

test_that("from_xml converts ANCHORARRAY back to #", {
  expect_equal(from_xml("=SUM(_xlfn.ANCHORARRAY(A1))"), "=SUM(A1#)")
})

test_that("from_xml converts SINGLE back to @", {
  expect_equal(from_xml("=_xlfn.SINGLE(A1:A10)"), "=@A1:A10")
})

# ── 10. Idempotency ──────────────────────────────────────────────────────────
test_that("to_xml is idempotent (already-prefixed formula unchanged)", {
  xml1 <- to_xml("=SEQUENCE(10)")
  xml2 <- to_xml(xml1)
  expect_equal(xml1, xml2)
})

test_that("from_xml is idempotent (already stripped formula unchanged)", {
  out1 <- from_xml("=_xlfn.SEQUENCE(10)")
  out2 <- from_xml(out1)
  expect_equal(out1, out2)
})

# ── 11. Round-trip ───────────────────────────────────────────────────────────
test_that("round_trip() returns consistent xml and formula", {
  rt <- round_trip("=FILTER(A1:A10, B1:B10 > 5)")
  expect_match(rt$xml,     "_xlfn._xlws.FILTER", fixed = TRUE)
  expect_match(rt$formula, "FILTER",             fixed = TRUE)
  expect_false(grepl("_xlfn", rt$formula, fixed = TRUE))
})

# ── 12. Localisation: German ─────────────────────────────────────────────────
test_that("German function names are translated to English in to_xml", {
  skip_if_not(has_terminology(), "needs terminology cache")
  result <- to_xml("=SUMME(A1:A10)", locale = "de")
  expect_match(result, "SUM", fixed = TRUE)
  expect_false(grepl("SUMME", result, fixed = TRUE))
})

test_that("from_xml can output German function names", {
  skip_if_not(has_terminology(), "needs terminology cache")
  result <- from_xml("=SUM(A1:A10)", locale = "de")
  expect_match(result, "SUMME", fixed = TRUE)
})

test_that("German SVERWEIS becomes VLOOKUP in OOXML", {
  skip_if_not(has_terminology(), "needs terminology cache")
  result <- to_xml("=SVERWEIS(A1,B:C,2,0)", locale = "de")
  expect_match(result, "VLOOKUP", fixed = TRUE)
})

# ── 13. Localisation: French ─────────────────────────────────────────────────
test_that("French SOMME is translated correctly", {
  skip_if_not(has_terminology(), "needs terminology cache")
  result <- to_xml("=SOMME(A1:A10)", locale = "fr")
  expect_match(result, "SUM", fixed = TRUE)
})

test_that("French RECHERCHEV is translated to VLOOKUP", {
  skip_if_not(has_terminology(), "needs terminology cache")
  result <- to_xml("=RECHERCHEV(A1,B:C,2,0)", locale = "fr")
  expect_match(result, "VLOOKUP", fixed = TRUE)
})

# ── 14. Vectorised wrappers ──────────────────────────────────────────────────
test_that("to_xml_v handles a vector of formulas", {
  input  <- c("=SUM(A1:A5)", "=SEQUENCE(10)", "=FILTER(A:A,B:B>0)")
  result <- to_xml(input)
  expect_length(result, 3)
  expect_equal(result[1], "=SUM(A1:A5)")
  expect_match(result[2], "_xlfn.SEQUENCE",    fixed = TRUE)
  expect_match(result[3], "_xlfn._xlws.FILTER", fixed = TRUE)
})

test_that("from_xml_v handles a vector of OOXML formulas", {
  input  <- c("=_xlfn.SEQUENCE(10)", "=_xlfn._xlws.FILTER(A:A,B:B>0)")
  result <- from_xml(input)
  expect_equal(result[1], "=SEQUENCE(10)")
  expect_equal(result[2], "=FILTER(A:A,B:B>0)")
})

# ── 15. function_prefix() utility ────────────────────────────────────────────
test_that("function_prefix returns correct tiers", {
  expect_equal(function_prefix("SUM"),      "legacy")
  expect_equal(function_prefix("SEQUENCE"), "xlfn")
  expect_equal(function_prefix("FILTER"),   "xlws")
  expect_equal(function_prefix("LAMBDA"),   "xlfn")
})

# ── 16. is_ooxml() utility ───────────────────────────────────────────────────
test_that("is_ooxml correctly identifies prefixed formulas", {
  expect_true(is_ooxml("=_xlfn.SEQUENCE(10)"))
  expect_false(is_ooxml("=SEQUENCE(10)"))
  expect_true(is_ooxml("=_xlfn.LAMBDA(_xlpm.x, x)"))
  expect_false(is_ooxml("=SUM(A1:A10)"))
})

# ── 17. supported_locales() ──────────────────────────────────────────────────
test_that("supported_locales returns expected codes", {
  skip_if_not(has_terminology(), "needs terminology cache")
  locs <- supported_locales()
  expect_true("de" %in% locs)
  expect_true("fr" %in% locs)
  expect_true("es" %in% locs)
})

# ── 18. Formula without leading '=' ──────────────────────────────────────────
test_that("formulas without '=' are handled gracefully", {
  expect_equal(to_xml("SUM(A1:A10)"), "=SUM(A1:A10)")
  expect_match(to_xml("SEQUENCE(10)"), "_xlfn.SEQUENCE", fixed = TRUE)
})

# ── 19. MAP / REDUCE / BYROW with LAMBDA args ────────────────────────────────
test_that("MAP with LAMBDA gets correct prefixes", {
  result <- to_xml("=MAP(A1:A5, LAMBDA(x, x*2))")
  expect_match(result, "_xlfn.MAP",    fixed = TRUE)
  expect_match(result, "_xlfn.LAMBDA", fixed = TRUE)
})

test_that("BYROW with LAMBDA gets correct prefixes", {
  result <- to_xml("=BYROW(A1:C3, LAMBDA(row, SUM(row)))")
  expect_match(result, "_xlfn.BYROW",  fixed = TRUE)
  expect_match(result, "_xlfn.LAMBDA", fixed = TRUE)
})

# ── 20. Complex real-world formula ───────────────────────────────────────────
test_that("complex nested formula is handled correctly", {
  f <- "=LET(data, FILTER(A1:D10, C1:C10>100), UNIQUE(SORT(data)))"
  result <- to_xml(f)
  expect_match(result, "_xlfn.LET",           fixed = TRUE)
  expect_match(result, "_xlfn._xlws.FILTER",  fixed = TRUE)
  expect_match(result, "_xlfn.UNIQUE",         fixed = TRUE)
  expect_match(result, "_xlfn._xlws.SORT",     fixed = TRUE)
})

# ── 21. @ followed by a function call → SINGLE wraps the call ────────────────
test_that("@FUNC(...) wraps in _xlfn.SINGLE", {
  expect_equal(
    to_xml("=@SUM(A1:A10)"),
    "=_xlfn.SINGLE(SUM(A1:A10))"
  )
  result <- to_xml("=@SEQUENCE(10)")
  expect_match(result, "_xlfn.SINGLE(",  fixed = TRUE)
  expect_match(result, "_xlfn.SEQUENCE", fixed = TRUE)
})

test_that("nested @FUNC nests SINGLEs correctly", {
  expect_equal(
    to_xml("=@OUTER(@INNER(A1))", warn_unknown = FALSE),
    "=_xlfn.SINGLE(OUTER(_xlfn.SINGLE(INNER(A1))))"
  )
})

# ── 22. LAMBDA body should not _xlpm-prefix non-parameter identifiers ────────
test_that("LAMBDA body named-range references are not _xlpm-prefixed", {
  # myRange is a named range, not a LAMBDA parameter
  result <- to_xml("=LAMBDA(x, SUM(myRange, x))")
  expect_match(result, "_xlpm.x",      fixed = TRUE)
  expect_false(grepl("_xlpm.myRange",  result, fixed = TRUE))
})

test_that("LET body named-range references are not _xlpm-prefixed", {
  result <- to_xml("=LET(a, 1, a + myRange)")
  expect_match(result, "_xlpm.a",      fixed = TRUE)
  expect_false(grepl("_xlpm.myRange",  result, fixed = TRUE))
})

test_that("LAMBDA(x, y) treats y as body, not as a second parameter", {
  # `y` is the body expression (a named range reference), not a LAMBDA param
  result <- to_xml("=LAMBDA(x, y)")
  expect_match(result, "_xlpm.x",  fixed = TRUE)
  expect_false(grepl("_xlpm.y", result, fixed = TRUE))
})

# ── 23. Number lexer: do not eat trailing +/- as part of a number ────────────
test_that("simple arithmetic round-trips through tokeniser correctly", {
  expect_equal(to_xml("=1+2"), "=1+2")
  expect_equal(to_xml("=A1+1"), "=A1+1")
  # Scientific notation still works
  expect_equal(to_xml("=1e-3+1"), "=1e-3+1")
  expect_equal(to_xml("=1.5E+2*A1"), "=1.5E+2*A1")
})

# ── 24. is_ooxml detects _xlws. tokens ───────────────────────────────────────
test_that("is_ooxml recognises bare _xlws. (hypothetical) tokens", {
  expect_true(is_ooxml("=_xlfn._xlws.FILTER(A1:A10,B1:B10>0)"))
  expect_true(is_ooxml("=_xlws.FOO(A1)"))   # hypothetical bare _xlws.
})

# ── 24b. Excel 2016 additions get _xlfn. prefix ──────────────────────────────
# CONCAT, IFS, SWITCH, MAXIFS, MINIFS all shipped in Excel 2016 as future
# functions — they must be prefixed with _xlfn.
test_that("Excel 2016 future functions get _xlfn. prefix", {
  for (fn in c("CONCAT", "IFS", "SWITCH", "MAXIFS", "MINIFS")) {
    expect_equal(function_prefix(fn), "xlfn", info = fn)
    expect_match(to_xml(sprintf("=%s(A1,B1)", fn)),
                 sprintf("_xlfn.%s", fn), fixed = TRUE, info = fn)
  }
  # And the round trip strips the prefix back
  expect_equal(from_xml("=_xlfn.CONCAT(A1,B1)"), "=CONCAT(A1,B1)")
  expect_equal(from_xml("=_xlfn.MAXIFS(A1,B1,\">0\")"),
               "=MAXIFS(A1,B1,\">0\")")
})

# ── 25. Registry: no name appears in more than one tier ──────────────────────
test_that("registry tiers are pairwise disjoint", {
  Lw <- spaghetti:::.spaghetti_env$LEGACY_WORKSHEET
  Lx <- spaghetti:::.spaghetti_env$LEGACY_XLM
  f  <- spaghetti:::.spaghetti_env$XLFN
  w  <- spaghetti:::.spaghetti_env$XLWS
  expect_length(intersect(Lw, Lx), 0L)
  expect_length(intersect(Lw, f),  0L)
  expect_length(intersect(Lw, w),  0L)
  expect_length(intersect(Lx, f),  0L)
  expect_length(intersect(Lx, w),  0L)
  expect_length(intersect(f,  w),  0L)
})

# ── 26. round_trip() returns named list with 'xml' and 'formula' ─────────────
test_that("round_trip() exposes formula element (not 'locale' / not 'excel')", {
  rt <- round_trip("=SEQUENCE(5)")
  expect_named(rt, c("xml", "formula"))
  expect_equal(rt$formula, "=SEQUENCE(5)")
})

# ── 27. Sheet-qualified anchor: Sheet1!A1# ───────────────────────────────────
test_that("sheet-qualified spill anchor wraps the full ref", {
  expect_equal(
    to_xml("=SUM(Sheet1!A1#)"),
    "=SUM(_xlfn.ANCHORARRAY(Sheet1!A1))"
  )
  expect_equal(
    from_xml("=SUM(_xlfn.ANCHORARRAY(Sheet1!A1))"),
    "=SUM(Sheet1!A1#)"
  )
})

test_that("quoted sheet-name anchor wraps the full ref", {
  expect_equal(
    to_xml("=SUM('My Sheet'!A1#)"),
    "=SUM(_xlfn.ANCHORARRAY('My Sheet'!A1))"
  )
})

# ── 28. Sheet-qualified implicit intersection: @Sheet1!A1:A10 ────────────────
test_that("sheet-qualified @ wraps the full ref in SINGLE", {
  expect_equal(
    to_xml("=@Sheet1!A1:A10"),
    "=_xlfn.SINGLE(Sheet1!A1:A10)"
  )
})

# ── 29. Multi-segment locale codes resolve correctly ─────────────────────────
test_that("multi-segment locale 'de-DE' falls back to 'de'", {
  skip_if_not(has_terminology(), "needs terminology cache")
  result <- to_xml("=SUMME(A1:A10)", locale = "de-DE")
  expect_match(result, "=SUM", fixed = TRUE)
  expect_false(grepl("SUMME", result, fixed = TRUE))
})

# ── 30. IDENT bindings (LAMBDA params) are not locale-translated ─────────────
test_that("LAMBDA param named 'sum' is not translated to a locale function", {
  skip_if_not(has_terminology(), "needs terminology cache")
  # _xlpm.sum should round-trip as 'sum', not as 'SUMME' (German) etc.
  # German output uses ';' as the argument separator.
  result <- from_xml("=_xlfn.LAMBDA(_xlpm.sum, _xlpm.sum + 1)(5)", locale = "de")
  expect_match(result, "LAMBDA(sum;", fixed = TRUE)
  expect_false(grepl("SUMME", result, fixed = TRUE))
})

# ── 31. Lexer emits REF tokens for cell references ───────────────────────────
test_that("lexer classifies bare cell refs as REF, not IDENT", {
  toks <- spaghetti:::.tokenise("A1+B2")
  types <- vapply(toks, function(t) t$type, character(1))
  expect_true("REF" %in% types)
  # Sheet-qualified ref is a single REF token
  toks2 <- spaghetti:::.tokenise("Sheet1!A1:B10")
  expect_equal(length(toks2), 1L)
  expect_equal(toks2[[1]]$type, "REF")
  expect_equal(toks2[[1]]$val,  "Sheet1!A1:B10")
})

# ── 32. Error literals ───────────────────────────────────────────────────────
test_that("error literals round-trip without being interpreted as anchors", {
  for (lit in c("#REF!", "#N/A", "#DIV/0!", "#VALUE!", "#NAME?", "#NUM!",
                "#NULL!", "#GETTING_DATA", "#SPILL!", "#CALC!", "#BLOCKED!",
                "#FIELD!")) {
    expect_equal(to_xml(paste0("=", lit)),       paste0("=", lit), info = lit)
    expect_equal(from_xml(paste0("=", lit)),     paste0("=", lit), info = lit)
  }
})

test_that("error literals inside a function call survive translation", {
  expect_equal(
    to_xml("=IFERROR(VLOOKUP(A1,B:C,2,0),#N/A)"),
    "=IFERROR(VLOOKUP(A1,B:C,2,0),#N/A)"
  )
})

test_that("an isolated # still parses as the spill-anchor operator", {
  expect_equal(to_xml("=A1#"), "=_xlfn.ANCHORARRAY(A1)")
  # # followed by non-uppercase: still anchor
  expect_equal(to_xml("=A1#+B1#"),
               "=_xlfn.ANCHORARRAY(A1)+_xlfn.ANCHORARRAY(B1)")
})

# ── 33. External workbook refs ───────────────────────────────────────────────
test_that("external workbook references are one REF token", {
  toks <- spaghetti:::.tokenise("[Book1]Sheet1!A1")
  expect_equal(length(toks), 1L)
  expect_equal(toks[[1]]$type, "REF")
  expect_equal(toks[[1]]$val,  "[Book1]Sheet1!A1")

  # Indexed form [1]Sheet1!A1
  toks2 <- spaghetti:::.tokenise("[1]Sheet1!A1")
  expect_equal(toks2[[1]]$val,  "[1]Sheet1!A1")

  # Quoted form '[Book1]Sheet1'!A1
  toks3 <- spaghetti:::.tokenise("'[Book1.xlsx]Sheet1'!A1")
  expect_equal(toks3[[1]]$val, "'[Book1.xlsx]Sheet1'!A1")
})

test_that("external workbook refs survive to_xml/from_xml round-trip", {
  expect_equal(
    to_xml("=SUM([Book1]Sheet1!A1:A10)"),
    "=SUM([Book1]Sheet1!A1:A10)"
  )
})

# ── 34. 3D refs ──────────────────────────────────────────────────────────────
test_that("3D references (Sheet1:Sheet5!A1) are one REF token", {
  toks <- spaghetti:::.tokenise("Sheet1:Sheet5!A1")
  expect_equal(length(toks), 1L)
  expect_equal(toks[[1]]$type, "REF")
  expect_equal(toks[[1]]$val,  "Sheet1:Sheet5!A1")
})

test_that("3D references round-trip through to_xml/from_xml", {
  expect_equal(
    to_xml("=SUM(Sheet1:Sheet5!A1)"),
    "=SUM(Sheet1:Sheet5!A1)"
  )
})

# ── 35. Structured table refs ────────────────────────────────────────────────
test_that("structured table refs are one REF token", {
  for (s in c("Table1[Col1]",
              "Table1[#Headers]",
              "Table1[[#All],[Col1]]",
              "Table1[@Col1]",
              "Table1[@[Col1]:[Col2]]")) {
    toks <- spaghetti:::.tokenise(s)
    expect_equal(length(toks), 1L, info = s)
    expect_equal(toks[[1]]$type, "REF", info = s)
    expect_equal(toks[[1]]$val,  s,     info = s)
  }
})

test_that("table refs survive @ wrapping", {
  expect_equal(
    to_xml("=@Table1[Col1]"),
    "=_xlfn.SINGLE(Table1[Col1])"
  )
})

test_that("table refs survive # spill-anchor", {
  expect_equal(
    to_xml("=Table1[Col1]#"),
    "=_xlfn.ANCHORARRAY(Table1[Col1])"
  )
})

# ── 36. Array literals ───────────────────────────────────────────────────────
test_that("array literals are one OTHER token with internals shielded", {
  toks <- spaghetti:::.tokenise("{1,2;3,4}")
  expect_equal(length(toks), 1L)
  expect_equal(toks[[1]]$val, "{1,2;3,4}")
})

test_that("array constants have the separators of the language", {
  skip_if_not(has_terminology(), "needs terminology cache")
  stored <- "=SUM({1.5,-2;3,4},A1)"
  expect_equal(from_xml(stored, locale = "es"), "=SUMA({1,5\\-2;3\\4};A1)")
  expect_equal(from_xml(stored, locale = "fr"), "=SOMME({1,5.-2;3.4};A1)")
  expect_equal(from_xml(stored, locale = "ja"), stored)
  stored <- c(stored, "=SUM({1,2;3,4})", "=SUM({1.5;2.5})", "=SUM({1.5})", "=SUM({1,2,3})", "=SUM({-0.5,1E-3;1.5E+20,0})",
              "=SUM({\"a.b\\c,d;e\"\"\",#N/A;#REF!,1})", "=SUM({#DIV/0!,#VALUE!})")
  for (lang in c("es", "fr", "it", "nl")) expect_equal(to_xml(from_xml(stored, locale = lang), locale = lang), stored)

  # both separators are read in every language with a decimal comma
  expect_equal(to_xml("=SOMME({1,5\\2;3\\4})", locale = "fr"), "=SUM({1.5,2;3,4})")
  # 1,2 is a number
  expect_equal(to_xml("=SOMME({1,2;3,4};A1)", locale = "fr"), "=SUM({1.2;3.4},A1)")
  # separators of the storage format
  expect_equal(to_xml("=SOMME({1,2,3};{\"a\",\"b\"};{1.5,2;3,4})", locale = "fr"), "=SUM({1,2,3},{\"a\",\"b\"},{1.5,2;3,4})")
  expect_equal(to_xml("=SUMA({1.5,2})", locale = "es"), "=SUM({1.5,2})")
})

test_that("array literals can contain string elements with separators", {
  expect_equal(
    to_xml('=COUNTIF(A1:A10,{"a","b","c"})'),
    '=COUNTIF(A1:A10,{"a","b","c"})'
  )
})

# ── 37. Nested SINGLE around a function call (from_xml) ──────────────────────
test_that("from_xml recursively transforms inside SINGLE(...)", {
  # Inside the SINGLE wrapper, the inner _xlfn.SEQUENCE prefix must be stripped
  expect_equal(
    from_xml("=_xlfn.SINGLE(_xlfn.SEQUENCE(10))"),
    "=@SEQUENCE(10)"
  )
})

test_that("from_xml recursively transforms inside ANCHORARRAY(...)", {
  expect_equal(
    from_xml("=_xlfn.ANCHORARRAY(_xlfn.SEQUENCE(10))"),
    "=SEQUENCE(10)#"
  )
})

# ── 38. Whitespace inside refs is collapsed ──────────────────────────────────
test_that("A1 : B10 with surrounding whitespace is one REF token", {
  toks <- spaghetti:::.tokenise("A1 : B10")
  refs <- vapply(toks, function(t) t$type, character(1)) == "REF"
  expect_equal(sum(refs), 1L)
  expect_equal(toks[[which(refs)]]$val, "A1:B10")
})

test_that("whitespace-in-ref survives anchor and SINGLE wrapping", {
  expect_equal(to_xml("=A1 : B10 #"), "=_xlfn.ANCHORARRAY(A1:B10)")
  expect_equal(to_xml("=@A1 : B10"),  "=_xlfn.SINGLE(A1:B10)")
  expect_equal(to_xml("=SUM(A1 : B10)"), "=SUM(A1:B10)")
})

test_that("intersection space between two refs is NOT merged", {
  # `A1:B10 C5:D15` is the range-intersection operator — leave the space.
  toks <- spaghetti:::.tokenise("A1:B10 C5:D15")
  types <- vapply(toks, function(t) t$type, character(1))
  expect_equal(types, c("REF", "OTHER", "REF"))
  expect_equal(toks[[2]]$val, " ")
})

test_that("intersection survives to_xml round-trip", {
  expect_equal(
    to_xml("=SUM(A1:B10 A5:D5)"),
    "=SUM(A1:B10 A5:D5)"
  )
})

test_that("function names passed as arguments get the _xleta. prefix", {
  expect_equal(to_xml("=GROUPBY(A1:A3,B1:B3,SUM)"), "=_xlfn.GROUPBY(A1:A3,B1:B3,_xleta.SUM)")
  expect_equal(to_xml("=PIVOTBY(A1:A3,B1:B3,C1:C3,average,,1)"), "=_xlfn.PIVOTBY(A1:A3,B1:B3,C1:C3,_xleta.AVERAGE,,1)")
  expect_equal(to_xml("=GROUPBY(A1:A3,B1:B3,PERCENTOF)"), "=_xlfn.GROUPBY(A1:A3,B1:B3,_xleta.PERCENTOF)")
  expect_equal(to_xml("=BYROW(A1:B3,SUM)"), "=_xlfn.BYROW(A1:B3,_xleta.SUM)")
  expect_equal(to_xml("=MAP(A1:A3,ABS)"), "=_xlfn.MAP(A1:A3,_xleta.ABS)")
  expect_equal(to_xml("=REDUCE(0,A1:A3,SUM)"), "=_xlfn.REDUCE(0,A1:A3,_xleta.SUM)")
  expect_equal(to_xml("=MAKEARRAY(2,2,PRODUCT)"), "=_xlfn.MAKEARRAY(2,2,_xleta.PRODUCT)")
  expect_equal(to_xml("=GROUPBY(A1:A3,B1:B3,MYAGG)"), "=_xlfn.GROUPBY(A1:A3,B1:B3,MYAGG)")
  expect_equal(to_xml("=GROUPBY(A1:A3,SUM,SUM)"), "=_xlfn.GROUPBY(A1:A3,SUM,_xleta.SUM)")
  expect_equal(to_xml("=BYCOL(A1:B3,LAMBDA(x,SUM(x)))"), "=_xlfn.BYCOL(A1:B3,_xlfn.LAMBDA(_xlpm.x,SUM(_xlpm.x)))")
  expect_equal(from_xml("=_xlfn.GROUPBY(A1:A3,B1:B3,_xleta.SUM)"), "=GROUPBY(A1:A3,B1:B3,SUM)")
  expect_true(is_ooxml("=_xlfn.BYROW(A1:B3,_xleta.SUM)"))
})

test_that("SINGLE and ANCHORARRAY are future functions and PY is worksheet only", {
  expect_equal(to_xml("=SINGLE(A1:A3)"), "=_xlfn.SINGLE(A1:A3)")
  expect_equal(to_xml("=ANCHORARRAY(A1)"), "=_xlfn.ANCHORARRAY(A1)")
  expect_equal(to_xml("=PY(0,1)"), "=_xlfn._xlws.PY(0,1)")
  expect_equal(function_prefix("PY"), "xlws")
})

test_that("optional LAMBDA parameters are stored with _xlop.", {
  expect_equal(to_xml("=LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(1)"),
               "=_xlfn.LAMBDA(_xlpm.x,_xlop.y,IF(_xlfn.ISOMITTED(_xlpm.y),_xlpm.x,_xlpm.x+_xlpm.y))(1)")
  expect_equal(from_xml("=_xlfn.LAMBDA(_xlpm.x,_xlop.y,IF(_xlfn.ISOMITTED(_xlpm.y),_xlpm.x,_xlpm.x+_xlpm.y))(1)"),
               "=LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(1)")
})

test_that("LET values are not names, names ignore case and bound names can be called", {
  expect_equal(to_xml("=LET(a,Rate,a*2)"), "=_xlfn.LET(_xlpm.a,Rate,_xlpm.a*2)")
  expect_equal(to_xml("=LET(x,1,y,x,x+y)"), "=_xlfn.LET(_xlpm.x,1,_xlpm.y,_xlpm.x,_xlpm.x+_xlpm.y)")
  expect_equal(to_xml("=LAMBDA(x,X+1)(2)"), "=_xlfn.LAMBDA(_xlpm.x,_xlpm.X+1)(2)")
  expect_equal(to_xml("=LET(f,LAMBDA(x,x*2),f(3))"), "=_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2),_xlpm.f(3))")
  expect_equal(from_xml("=_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2),_xlpm.f(3))"), "=LET(f,LAMBDA(x,x*2),f(3))")
})

test_that("functions inside HSTACK in the GROUPBY function slot get _xleta.", {
  expect_equal(to_xml("=GROUPBY(A1:A3,B1:B3,HSTACK(SUM,AVERAGE))"),
               "=_xlfn.GROUPBY(A1:A3,B1:B3,_xlfn.HSTACK(_xleta.SUM,_xleta.AVERAGE))")
  expect_equal(to_xml("=HSTACK(SUM,AVERAGE)"), "=_xlfn.HSTACK(SUM,AVERAGE)")
  expect_equal(to_xml("=BYROW({1,2;3,4},SUM)"), "=_xlfn.BYROW({1,2;3,4},_xleta.SUM)")
})

test_that("@ takes whole columns, whole rows and spilled ranges", {
  expect_equal(to_xml("=@A:A"), "=_xlfn.SINGLE(A:A)")
  expect_equal(to_xml("=ROUND(@A:$B,2)"), "=ROUND(_xlfn.SINGLE(A:$B),2)")
  expect_equal(to_xml("=@1:3"), "=_xlfn.SINGLE(1:3)")
  expect_equal(to_xml("=@A$1:A$3"), "=_xlfn.SINGLE(A$1:A$3)")
  expect_equal(to_xml("=SUM(A$1#)"), "=SUM(_xlfn.ANCHORARRAY(A$1))")
  expect_equal(to_xml("=@B1#+1"), "=_xlfn.SINGLE(_xlfn.ANCHORARRAY(B1))+1")
  expect_equal(from_xml("=_xlfn.SINGLE(A:A)"), "=@A:A")
  expect_equal(from_xml("=_xlfn.SINGLE(_xlfn.ANCHORARRAY(B1))"), "=@B1#")
})

test_that("trim references are stored as _TRO_ functions", {
  expect_equal(to_xml("=A1:.A10"), "=_xlfn._TRO_TRAILING(A1:A10)")
  expect_equal(to_xml("=SUM(A1.:.B5)"), "=SUM(_xlfn._TRO_ALL(A1:B5))")
  expect_equal(to_xml("=A1.:A10"), "=_xlfn._TRO_LEADING(A1:A10)")
  expect_equal(to_xml("=A:.A"), "=_xlfn._TRO_TRAILING(A:A)")
  expect_equal(to_xml("=Sheet1!A1:.B3"), "=_xlfn._TRO_TRAILING(Sheet1!A1:B3)")
  expect_equal(to_xml("=IF(A1>1.5,2,3)"), "=IF(A1>1.5,2,3)")
  # column E looks like the exponent of a number
  expect_equal(to_xml("=SUM(A1:.E5)+1"), "=SUM(_xlfn._TRO_TRAILING(A1:E5))+1")
  expect_equal(to_xml("=SUM(A1.:.E5)"), "=SUM(_xlfn._TRO_ALL(A1:E5))")
  expect_equal(to_xml("=SUM(A1:.EF5)"), "=SUM(_xlfn._TRO_TRAILING(A1:EF5))")
  expect_equal(to_xml("=SUM(A$1:.E$5)"), "=SUM(_xlfn._TRO_TRAILING(A$1:E$5))")
  expect_equal(to_xml("=SUM(A1:.$E$5)"), "=SUM(_xlfn._TRO_TRAILING(A1:$E$5))")
  expect_equal(to_xml("=SUM(A:.E)"), "=SUM(_xlfn._TRO_TRAILING(A:E))")
  expect_equal(from_xml("=_xlfn._TRO_TRAILING(A1:A10)"), "=A1:.A10")
  expect_equal(from_xml("=SUM(_xlfn._TRO_ALL(Sheet1!A1:B5))"), "=SUM(Sheet1!A1.:.B5)")
  expect_equal(from_xml("=_xlfn._TRO_LEADING(_xlfn.SEQUENCE(3))"), "=TRIMRANGE(SEQUENCE(3),1,1)")
})

test_that("LAMBDA and LET names are found with a semicolon separator", {
  local_mocked_bindings(.get_sep = function(locale) if (is.null(locale)) "," else ";",
                        .locale_to_english = function(fn_name, locale) fn_name)
  toks <- .tokenise("=LAMBDA(x;y;x+y)(1;2)", sep = ";")
  expect_equal(.detokenise(.transform_to_xml(toks, locale = "xx", warn_unknown = FALSE)),
               "=_xlfn.LAMBDA(_xlpm.x,_xlpm.y,_xlpm.x+_xlpm.y)(1,2)")
})

test_that("TRUE and FALSE are LET values, not names, and _xludf. calls stay as they are", {
  expect_equal(to_xml("=LET(x,TRUE,x+1)"), "=_xlfn.LET(_xlpm.x,TRUE,_xlpm.x+1)")
  expect_equal(suppressWarnings(to_xml("=_xludf.TEXTJOIN(\",\",TRUE,A1:A3)")), "=_xludf.TEXTJOIN(\",\",TRUE,A1:A3)")
})

test_that("calls of defined names and user-defined functions are stored bare", {
  expect_warning(x <- to_xml("=MyFact(5)"), "Unknown function")
  expect_equal(x, "=MyFact(5)")
  expect_equal(function_prefix("MYFACT"), "legacy")
  expect_equal(suppressWarnings(to_xml("=BYROW(A1:A3,LAMBDA(r,MySum(r)))")),
               "=_xlfn.BYROW(A1:A3,_xlfn.LAMBDA(_xlpm.r,MySum(_xlpm.r)))")
})

test_that("text constants with more than 255 characters are stored in pieces", {
  x <- strrep("x", 255L)
  expect_equal(to_xml(paste0("=LEN(\"", x, "\")")), paste0("=LEN(\"", x, "\")"))
  long <- paste0("=IF(A1=\"", x, "y\",\"b\",@A1)")
  stored <- paste0("=IF(A1=_xlfn._LONGTEXT(\"", x, "\",\"y\"),\"b\",_xlfn.SINGLE(A1))")
  expect_equal(to_xml(long), stored)
  expect_equal(from_xml(stored), long)

  expect_equal(from_xml("=_xlfn.LONGTEXT(\"a\",\"b\")&\"c\""), "=\"ab\"&\"c\"")

  # a doubled quote counts once and stays in one piece
  quotes <- paste0("=\"", strrep("\"\"", 300L), "\"")
  stored <- to_xml(quotes)
  expect_equal(stored, paste0("=_xlfn._LONGTEXT(\"", strrep("\"\"", 255L), "\",\"", strrep("\"\"", 45L), "\")"))
  expect_equal(from_xml(stored), quotes)
  mixed <- paste0("=\"", strrep("a\"\"b", 1365L), "\"&\"z\"")
  expect_equal(round_trip(mixed)$formula, mixed)

  # too long, see check_formula()
  much <- paste0("=\"", strrep("x", 4096L), "\"")
  expect_equal(to_xml(much), much)
})

test_that("newer functions get the prefix", {
  fns <- c("COPILOT", "LONGTEXT", "STOCKHISTORY", "TRANSLATE", "DETECTLANGUAGE", "IMPORTTEXT", "IMPORTCSV", "FLATTEN", "HAS", "HASANY", "HASALL", "ENTITY", "FORMATNUMBER")
  expect_equal(function_prefix(fns), rep("xlfn", length(fns)))
  expect_equal(to_xml("=TRANSLATE(A1,\"en\",\"de\")"), "=_xlfn.TRANSLATE(A1,\"en\",\"de\")")
  expect_equal(from_xml("=_xlfn.STOCKHISTORY(\"MSFT\",46023)"), "=STOCKHISTORY(\"MSFT\",46023)")
})

test_that("the brackets of @(...) survive a round trip", {
  stored <- c("=_xlfn.SINGLE(A1:A3+1)", "=_xlfn.SINGLE(1/0)", "=_xlfn.SINGLE(-A1:A3)", "=_xlfn.SINGLE(5)", "=_xlfn.SINGLE(\"a\")",
              "=2*_xlfn.SINGLE(SUM(A1)+_xlfn.SINGLE(B1:B3))", "=_xlfn.SINGLE(SUM(A1)*(B1:B2))", "=_xlfn.SINGLE(A:A)",
              "=_xlfn.SINGLE(_xlfn.LAMBDA(_xlpm.x,_xlpm.x)(A1:A3))", "=IF(_xlfn.SINGLE((A1:A2,B1:B2)),1,2)")
  for (f in stored) expect_equal(to_xml(from_xml(f)), f)
  expect_equal(from_xml("=_xlfn.SINGLE(A1:A3+1)"), "=@(A1:A3+1)")
  expect_equal(from_xml("=_xlfn.SINGLE(_xlfn.SEQUENCE(3))"), "=@SEQUENCE(3)")
  expect_equal(to_xml("=@ (A1:A3+1)*2"), "=_xlfn.SINGLE(A1:A3+1)*2")
})

test_that("a range can end with a function or on a sheet", {
  expect_equal(to_xml("=SUM(Data!D2:INDEX(Data!D2:D6,3))"), "=SUM(Data!D2:INDEX(Data!D2:D6,3))")
  expect_equal(to_xml("=SUM(A1:XLOOKUP(1,A1:A3,B1:B3))"), "=SUM(A1:_xlfn.XLOOKUP(1,A1:A3,B1:B3))")
  expect_equal(vapply(.tokenise("=Data!D2:INDEX(A1)"), `[[`, "", "val"), c("Data!D2", ":", "INDEX", "(", "A1", ")"))
  expect_equal(to_xml("=@Sheet1!#REF!+Sheet1!#REF!#"), "=_xlfn.SINGLE(Sheet1!#REF!)+_xlfn.ANCHORARRAY(Sheet1!#REF!)")
})

test_that("a trim reference in storage format stays as it is", {
  stored <- "=SUM(_xlfn._TRO_TRAILING(A1:B5))"
  expect_silent(got <- to_xml(stored))
  expect_equal(got, stored)
})

test_that("decimal commas are not separators", {
  join <- function(x) vapply(.tokenise(x, sep = ";"), `[[`, "", "val")
  expect_equal(join("=F(1,5;2)"), c("F", "(", "1,5", ";", "2", ")"))
  expect_equal(join("=1,5E-3+2,5"), c("1,5E-3", "+", "2,5"))
  expect_equal(join("=F(,5;-,5)"), c("F", "(", ",5", ";", "-", ",5", ")"))
  # no semicolon, and a comma that cannot be a decimal mark
  expect_equal(join("=F(A1,2)"), c("F", "(", "A1", ",", "2", ")"))
  expect_equal(join("=F(1,2,3)"), c("F", "(", "1", ",", "2", ",", "3", ")"))
  expect_equal(join("=F(\"1,5\";A1)"), c("F", "(", "\"1,5\"", ";", "A1", ")"))
})

test_that("numbers, TRUE and FALSE, errors and arrays are translated", {
  skip_if_not(has_terminology(), "needs terminology cache")
  expect_equal(to_xml("=SOMME(1,5;,5;A1)", locale = "fr"), "=SUM(1.5,0.5,A1)")
  expect_equal(from_xml("=SUM(1.5,.5,A1)", locale = "fr"), "=SOMME(1,5;0,5;A1)")
  expect_equal(to_xml("=SOMME({1,5\\2;3\\\"a\\,b\"};1)", locale = "fr"), "=SUM({1.5,2;3,\"a\\,b\"},1)")
  stored <- c("=IF(TRUE,1.5,FALSE)", "=IF(A1=#VALUE!,#N/A,#NAME?)", "=SUM(1.5)", "=_xlfn.SINGLE(1.5)+1E-3",
              "=IF(#NULL!,#REF!,#NUM!)+#DIV/0!", "=\"1.5\"&TRUE")
  for (lang in c("fr", "es", "de", "it", "nl")) expect_equal(to_xml(from_xml(stored, locale = lang), locale = lang), stored)
  expect_equal(from_xml("=IF(A1=#VALUE!,1,#NAME?)", locale = "fr"), "=SI(A1=#VALEUR!;1;#NOM?)")
  expect_equal(from_xml("=IF(A1=#NUM!,1,2)", locale = "es"), "=SI(A1=#\u00a1NUM!;1;2)")
  # languages with a comma between arguments
  expect_equal(from_xml("=SUM(1.5,2)", locale = "ja"), "=SUM(1.5,2)")
})

test_that("letters outside of ASCII belong to a name", {
  sheet <- "\u00c9t\u00e91"
  name  <- "\u03b1_\u03b2"
  expect_equal(to_xml(paste0("=", sheet, "!A1#")), paste0("=_xlfn.ANCHORARRAY(", sheet, "!A1)"))
  expect_equal(to_xml(paste0("=@", name)), paste0("=_xlfn.SINGLE(", name, ")"))
  stored <- paste0("=_xlfn.LET(_xlpm.", name, ",1,_xlpm.", name, "+1)")
  expect_equal(to_xml(paste0("=LET(", name, ",1,", name, "+1)")), stored)
  expect_equal(to_xml(from_xml(stored)), stored)
  expect_equal(vapply(.tokenise(paste0("=caf\u00e91+", sheet, "(A1)")), `[[`, "", "val"), c("caf\u00e91", "+", sheet, "(", "A1", ")"))
  expect_equal(shift_formula(paste0("=", sheet, "!A1+caf\u00e91"), 1), paste0("=", sheet, "!A2+caf\u00e91"))
  expect_equal(formula_refs(paste0("=", sheet, "!A1"))$sheet, sheet)
  # signs do not
  expect_equal(length(.tokenise("=a\u00d7b")), 3L)
})

test_that("localized function names outside of ASCII are translated", {
  skip_if_not(has_terminology(), "needs terminology cache")
  local_mocked_bindings(.locale_to_english = function(fn_name, locale) if (fn_name == "D\u00c9CALER") "OFFSET" else fn_name)
  expect_equal(to_xml("=D\u00c9CALER(A1;1;0)", locale = "fr"), "=OFFSET(A1,1,0)")
})

test_that("@ and # work on names", {
  stored <- c("=_xlfn.LAMBDA(_xlpm.x,_xlfn.SINGLE(_xlpm.x))(A1:A3)", "=SUM(_xlfn.ANCHORARRAY(sales))",
              "=_xlfn.LET(_xlpm.x,A1,_xlfn.SINGLE(_xlfn.ANCHORARRAY(_xlpm.x)))")
  shown <- c("=LAMBDA(x,@x)(A1:A3)", "=SUM(sales#)", "=LET(x,A1,@x#)")
  expect_equal(to_xml(shown), stored)
  expect_equal(from_xml(stored), shown)
})

test_that("English formulas can have a decimal comma", {
  shown  <- c("=IF(TRUE;0;1,5)", "=SUM({1,5\\2;3\\4};1)", "=LET(x;,5;x+1)", "=IF(A1=#N/A;1;2)", "=SQRT(0,5)")
  stored <- c("=IF(TRUE,0,1.5)", "=SUM({1.5,2;3,4},1)", "=_xlfn.LET(_xlpm.x,0.5,_xlpm.x+1)", "=IF(A1=#N/A,1,2)", "=SQRT(0.5)")
  expect_equal(to_xml(shown, dec = ","), stored)
  expect_equal(to_xml(from_xml(stored, dec = ","), dec = ","), stored)
  expect_equal(from_xml(stored, dec = ",")[-3L], shown[-3L])
  expect_equal(nrow(check_formula(shown, full = TRUE, quiet = TRUE, dec = ",")), 0L)
  expect_equal(check_formula("=ROUND(1,5)", full = TRUE, dec = ",")$message, "ROUND takes 2 arguments, not 1")
  expect_equal(xlex("=F(1,5;2)", print = FALSE, dec = ",")$val, c("F", "(", "1,5", ";", "2", ")"))
  expect_equal(from_xml("=SUM(1.5,2)", dec = "."), "=SUM(1.5,2)")
  expect_error(to_xml("=1", dec = ";"))
})

test_that("a worksheet function with the spelling of a bound name stays a function", {
  expect_equal(to_xml("=LET(max, 3, MAX(1, max))"), "=_xlfn.LET(_xlpm.max, 3, MAX(1, _xlpm.max))")
  expect_equal(to_xml("=LAMBDA(rows, rows + ROWS(A1:A3))"), "=_xlfn.LAMBDA(_xlpm.rows, _xlpm.rows + ROWS(A1:A3))")
  expect_equal(to_xml("=LET(sort, 1, SORT(A1:A3))"), "=_xlfn.LET(_xlpm.sort, 1, _xlfn._xlws.SORT(A1:A3))")
  # not a worksheet function
  expect_equal(to_xml("=LET(twice, LAMBDA(x, x * 2), twice(4))"), "=_xlfn.LET(_xlpm.twice, _xlfn.LAMBDA(_xlpm.x, _xlpm.x * 2), _xlpm.twice(4))")
  expect_equal(to_xml("=LET(max, LAMBDA(x, x * 2), max(4))"), "=_xlfn.LET(_xlpm.max, _xlfn.LAMBDA(_xlpm.x, _xlpm.x * 2), _xlpm.max(4))")
  expect_equal(from_xml("=_xlfn.LET(_xlpm.max, 3, MAX(1, _xlpm.max))"), "=LET(max, 3, MAX(1, max))")
})

test_that("a name that is spelled like a cell without a column gets its prefix", {
  expect_equal(to_xml("=LET(input1, 1, xfe2, 2, input1 + xfe2 + A1)"), "=_xlfn.LET(_xlpm.input1, 1, _xlpm.xfe2, 2, _xlpm.input1 + _xlpm.xfe2 + A1)")
  expect_equal(to_xml("=LAMBDA(rate2026, rate2026 * B1)"), "=_xlfn.LAMBDA(_xlpm.rate2026, _xlpm.rate2026 * B1)")
  expect_equal(to_xml("=rate2026 * XFD1048576"), "=rate2026 * XFD1048576")
})

test_that("trim references with absolute cells are stored", {
  expect_equal(to_xml("=SUM($A$1.:.$A$10)"), "=SUM(_xlfn._TRO_ALL($A$1:$A$10))")
  expect_equal(to_xml("=SUM(S!$A$1.:$B$3)"), "=SUM(_xlfn._TRO_LEADING(S!$A$1:$B$3))")
  expect_equal(to_xml("=SUM($A$1:.$B$3)"), "=SUM(_xlfn._TRO_TRAILING($A$1:$B$3))")
  expect_equal(to_xml("=SUM($A.:.$B)"), "=SUM(_xlfn._TRO_ALL($A:$B))")
})

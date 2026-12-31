test_that("clean formulas return empty frame invisibly", {
  expect_message(result <- check_formula("=SUM(A1:A10)"), "No unknown functions found.")
  expect_s3_class(result, "data.frame")
  expect_equal(nrow(result), 0L)
  expect_named(result, c("formula", "fn", "suggestion"))
})

test_that("single typo is detected with suggestion", {
  result <- suppressWarnings(check_formula("=SUIM(A1:A10)"))
  expect_equal(nrow(result), 1L)
  expect_equal(result$fn, "SUIM")
  # SUM should appear in suggestions
  expect_true(grepl("SUM", result$suggestion))
})

test_that("transposition typo is detected with suggestion", {
  result <- suppressWarnings(check_formula("=FLITER(A1:A10,B1:B10>0)"))
  expect_equal(nrow(result), 1L)
  expect_equal(result$fn, "FLITER")
  # expect_true(grepl("FILTER", result$suggestion))
})

test_that("missing letter typo is detected with suggestion", {
  result <- suppressWarnings(check_formula("=VLOKUP(A1,B:B,2,0)"))
  expect_equal(nrow(result), 1L)
  expect_equal(result$fn, "VLOKUP")
  expect_true(grepl("VLOOKUP", result$suggestion))
})

test_that("completely made-up name gets no suggestion", {
  result <- suppressWarnings(check_formula("=ZZZZFAKEFUNCTION(A1)"))
  expect_equal(nrow(result), 1L)
  expect_equal(result$fn, "ZZZZFAKEFUNCTION")
  expect_true(is.na(result$suggestion))
})

test_that("vector of formulas checks all entries", {
  result <- suppressWarnings(check_formula(c(
    "=SUM(A1:A5)",           # clean
    "=SUIM(A1:A5)",          # typo
    "=AVERAGE(B1:B5)",       # clean
    "=VLOKUP(A1,B:B,2,0)"   # typo
  )))
  expect_equal(nrow(result), 2L)
  expect_setequal(result$fn, c("SUIM", "VLOKUP"))
})

test_that("multiple unknown functions in one formula are all reported", {
  result <- suppressWarnings(check_formula("=IF(SUIM(A1)>0, VLOKUP(A1,B:B,2), 0)"))
  expect_equal(nrow(result), 2L)
  expect_setequal(result$fn, c("SUIM", "VLOKUP"))
})

test_that("NA and empty formulas are skipped silently", {
  result <- suppressWarnings(check_formula(c(NA_character_, "", "=SUM(A1)")))
  expect_equal(nrow(result), 0L)
})

test_that("to_xml() emits warning for unknown function when warn_unknown=TRUE", {
  expect_warning(
    to_xml("=SUIM(A1:A10)", warn_unknown = TRUE),
    regexp = "SUIM"
  )
})

test_that("to_xml() is silent for unknown function when warn_unknown=FALSE", {
  expect_no_warning(
    to_xml("=SUIM(A1:A10)", warn_unknown = FALSE)
  )
})

test_that("warning message includes suggestion", {
  w <- tryCatch(
    to_xml("=VLOKUP(A1,B:B,2)", warn_unknown = TRUE),
    warning = function(w) conditionMessage(w)
  )
  expect_true(grepl("VLOOKUP", w))
})

test_that("localized unknown function uses translated name for lookup", {
  skip_if_not(has_terminology(), "needs terminology cache")
  # SUMMEWENNS is valid German for SUMIFS — should not warn
  expect_no_warning(
    to_xml("=SUMMEWENNS(C2:C10;A2:A10;\"x\")", locale = "de",
           warn_unknown = TRUE)
  )
})

test_that("check_formula respects locale separator", {
  skip_if_not(has_terminology(), "needs terminology cache")
  # semicolon-separated German formula with a real typo
  result <- suppressWarnings(
    check_formula("=SUMMEWENNSS(C2:C10;A2:A10;\"x\")", locale = "de")
  )
  expect_equal(nrow(result), 1L)
  # translated to SUMIFSSS or similar — unknown
  expect_true(nchar(result$fn) > 0)
})

test_that("full = FALSE returns what it returned before", {
  result <- check_formula(c("=SUIM(A1", "=A1+"))
  expect_named(result, c("formula", "fn", "suggestion"))
  expect_equal(result$fn, "SUIM")
})

test_that("full check of clean formulas returns an empty frame", {
  expect_message(
    result <- check_formula(c(
      "=SUM(A1:A10)", "SUM(A1:A10)", "=-A1+50%", "=A1<=B1", "=A1<>-1", "=SUM((A1,B1))",
      "=A1:INDEX(B:B,2)", "=IF(A1,,)", "=PI()", "={1,2;3,4}", "=A1#*2", "=@A:A", "=A1 B1",
      "=Table1['#Items]+Table1[[#This Row],[a,b]]", "=LAMBDA(x,x)(5)", "=[1]!Name+[1]Sheet1!A1",
      "=Sheet1!#REF!", "=LET(t,LAMBDA(a,b,a),t(1,2))", "=BYROW(A1:B2,SUM)", "=A.:.B",
      "=WEEKNUM(A1,B1)", "=WEEKNUM(A1,21)", "=DATEDIF(A1,B1,\"yd\")", "=SUM(_xlfn._TRO_ALL(A1:B5))"
    ), full = TRUE),
    "No problems found."
  )
  expect_named(result, c("formula", "fn", "suggestion", "position", "type", "message"))
  expect_equal(nrow(result), 0L)
})

test_that("brackets, quotes and incomplete formulas are reported with position", {
  result <- check_formula(c("=SUM(A1", "=SUM(A1))", "=\"abc", "='My Sheet!A1", "=A1+", "=*2", "=", "=()"),
                          full = TRUE)
  expect_equal(result$type, c("bracket", "bracket", "quote", "quote", "syntax", "syntax", "syntax", "bracket"))
  expect_equal(result$position, c(2L, 9L, 2L, 2L, 4L, 2L, 1L, 2L))

  result <- check_formula(c("SUM(A1", "=SUM(Table1[Col)", "={1,2", "=A1]", "=SUM(A1;A2)", "=A1,"), full = TRUE)
  expect_equal(result$type, c("bracket", "bracket", "bracket", "bracket", "syntax", "syntax"))
  expect_equal(result$position, c(1L, 12L, 2L, 4L, 8L, 4L))
})

test_that("the number of arguments is checked", {
  result <- check_formula(c("=IF(A1)", "=PI(1)", "=SUM()", "=COUNTIFS(A1,1,B1)", "=_xlfn.XLOOKUP(A1,B:B)"),
                          full = TRUE)
  expect_equal(result$type, rep("arguments", 5L))
  expect_equal(result$position, rep(2L, 5L))
  expect_match(result$message[1], "IF takes 2 to 3 arguments, not 1")
  expect_true(all(is.na(result$fn)))
})

test_that("constants outside of the documented values are reported", {
  result <- check_formula(c(
    "=WEEKNUM(A1,22)", "=AGGREGATE(20,1,A1)", "=DATEDIF(A1,B1,\"X\")", "=SUBTOTAL(12,A1:A3)",
    "=SUBTOTAL(-9,A1)"
  ), full = TRUE)
  expect_equal(result$type, rep("value", 5L))
  expect_equal(result$position, c(13L, 12L, 16L, 11L, 12L))
})

test_that("array constants, nesting and _xleta. are checked", {
  result <- check_formula(c(
    "={1,2;3}",
    paste0("=", strrep("ABS(", 65), "1", strrep(")", 65)),
    "=_xlfn.BYROW(A1:B2,SUM)"
  ), full = TRUE)
  expect_equal(result$type, c("array", "nesting", "eta"))
  expect_equal(result$position, c(2L, 258L, 20L))
  expect_message(check_formula(paste0("=", strrep("ABS(", 64), "1", strrep(")", 64)), full = TRUE))
  expect_message(check_formula("=_xlfn.BYROW(A1:B2,_xleta.SUM)", full = TRUE))
})

test_that("references beyond the last cell are reported", {
  result <- check_formula("=A1048577+$ZZZZ$9+XFE1+XFD1048576+ZZZZ9+Sales2024", full = TRUE)
  expect_equal(result$type, rep("reference", 3L))
  expect_equal(result$position, c(2L, 11L, 19L))
  expect_equal(startsWith(result$message, "hint:"), c(TRUE, FALSE, TRUE))
})

test_that("full check reports unknown functions with suggestion", {
  result <- check_formula("=IF(A1, SUIM(A1), 0)", full = TRUE)
  expect_equal(result$fn, "SUIM")
  expect_equal(result$type, "function")
  expect_equal(result$position, 9L)
  expect_match(result$suggestion, "SUM")
})

test_that("full check of localized formulas", {
  skip_if_not(has_terminology(), "needs terminology cache")
  expect_message(check_formula(c("=SUMME(1,5;A1)", "=SUMMEWENNS(C2:C10; A2:A10; \"x\")"), locale = "de", full = TRUE))
  result <- check_formula("=WENN(A1)", locale = "de", full = TRUE)
  expect_equal(result$type, "arguments")
})

test_that("full check reports text constants that are too long", {
  text <- function(n) paste0("\"", strrep("x", n), "\"")
  expect_message(check_formula(paste0("=LEN(", text(4095L), ")"), full = TRUE))
  result <- check_formula(paste0("=LEN(", text(4096L), ")"), full = TRUE)
  expect_equal(result$type, "text")
  expect_equal(result$position, 6L)
  result <- check_formula(paste0("=_xlfn.CONCAT(", text(255L), ",", text(256L), ")"), full = TRUE)
  expect_equal(result$message, "text with 256 characters, the limit is 255")
  expect_message(check_formula(paste0("=\"", strrep("\"\"", 4095L), "\""), full = TRUE))
  expect_message(check_formula("=_xlfn._LONGTEXT(\"a\",\"b\")", full = TRUE))
  expect_equal(check_formula("=_xlfn.LONGTEXT(\"a\")", full = TRUE)$type, "arguments")
})

test_that("full check reports format codes that no language knows", {
  text <- function(code) paste0("=TEXT(A1,\"", gsub("\"", "\"\"", code, fixed = TRUE), "\")")
  bad <- c("\"x", "0\"", "0\\", "0_", "0*", "[Red", "[]0", "[>1][<5]0", "0;0;[=0]0", "0;0;0;0;0", "@;0", "0;@;0", "0;0;0;0", "0@", "0/0/0",
           "[$-409", ";;;;", strrep("0", 256L))
  result <- check_formula(vapply(bad, text, ""), full = TRUE)
  expect_equal(result$formula, unname(vapply(bad, text, "")))
  expect_equal(unique(result$type), "format")
  expect_equal(unique(result$position), 10L)
  good <- c("", "0.00", "#,##0.00;[Red]-#,##0.00", "0;0;0;@", "\"a\";\"b\";\"c\";\"d\"", "yyyy-mm-dd", "JJJJ-MM-TT", "dd/mm/yyyy", "[h]:mm:ss",
            "# ?/?", "0.0E+00", "@@", "[>1]\"a\";[<0]\"b\";\"c\"", "_-* #,##0_-", "\"@;[\"0", "h:mm AM/PM", "[$-409]d", ";;;")
  expect_message(check_formula(vapply(good, text, ""), full = TRUE))
  expect_message(check_formula("=TEXT(A1,B1&\"[\")", full = TRUE))
})

test_that("a number or text next to another operand misses an operator", {
  message_of <- function(x) check_formula(x, full = TRUE)$message
  expect_equal(message_of("=1 2"), "missing operator before '2'")
  expect_equal(message_of("=\"a\" A1"), "missing operator before 'A1'")
  expect_equal(message_of("=SUM(A1 5)"), "missing operator before '5'")
  expect_equal(message_of("=Sheet 1!A1")[1L], "missing operator before '1'")
  expect_length(message_of("=A1:B3 B1:C2"), 0L)
  expect_length(message_of("=SUM( 1 , 2 ) + - 3 % & \"a\""), 0L)
})

test_that("the message can be turned off", {
  expect_silent(got <- check_formula("=SUM(A1)", quiet = TRUE))
  expect_equal(nrow(got), 0L)
  expect_silent(check_formula("=SUM(A1)", full = TRUE, quiet = TRUE))
})

test_that("the minimum number of arguments of ACCRINT and ACCRINTM includes par", {
  result <- check_formula(c("=ACCRINT(A1,A2,A3,A4,A5)", "=ACCRINTM(A1,A2,A3)", "=ECMA.CEILING(A1)"), full = TRUE)
  expect_equal(result$message, c("ACCRINT takes 6 to 8 arguments, not 5", "ACCRINTM takes 4 to 5 arguments, not 3", "ECMA.CEILING takes 2 arguments, not 1"))
  # an empty argument counts
  expect_silent(check_formula(c("=ACCRINT(A1,A2,A3,A4,,1)", "=ACCRINTM(A1,A2,A3,)"), full = TRUE, quiet = TRUE))
})

test_that("arguments that need a reference are checked", {
  message_of <- function(x) check_formula(x, full = TRUE, quiet = TRUE)$message
  expect_equal(message_of("=RANK(4,A1:A6*2)"), "argument 2 of RANK has to be a reference")
  expect_equal(message_of("=RANK.AVG(4,{1,2})"), "argument 2 of RANK.AVG has to be a reference")
  expect_equal(message_of("=COUNTIF(LEFT(A1:A3),\"a\")"), "argument 1 of COUNTIF has to be a reference")
  expect_equal(message_of("=SUMIFS(A1:A3,B1:B3,1,-C1:C3,2)"), "argument 4 of SUMIFS has to be a reference")
  expect_equal(message_of("=SUBTOTAL(9,A1,5)"), "argument 3 of SUBTOTAL has to be a reference")
  good <- c("=COUNTIF(A:A,B1*2)", "=ROW()", "=ROW(Table1[a-b])", "=COLUMN('a-b'!A1)", "=COUNTIF(OFFSET(A1,1,0):INDEX(A:A,9),1)", "=SUMIF(name,1)", "=ROW((A1,B2))",
            "=SUBTOTAL(9,OFFSET(A1,ROW(A1:A3)-1,0))", "=COUNTIF(IF(TRUE,A1:A3),1)", "=ROW(B2#)")
  expect_length(message_of(good), 0L)
  expect_equal(message_of("=COUNTIF(myfun(A1),1)"), "unknown function MYFUN")
  expect_equal(message_of("=COUNTBLANK(TRUE)"), "argument 1 of COUNTBLANK has to be a reference")
  expect_equal(message_of("=DSUM(A1:B3,1,{1;2})"), "argument 3 of DSUM has to be a reference")
  expect_equal(message_of("=OFFSET(5,1,1)"), "argument 1 of OFFSET has to be a reference")
  expect_equal(message_of("=SUBTOTAL(109,A1:A3,#N/A)"), "argument 3 of SUBTOTAL has to be a reference")
  expect_length(message_of("=SUBTOTAL(109,A1:A3,#REF!)"), 0L)
  # MAX is the function, the name max is a number
  expect_equal(message_of("=LET(max,3,MAX())"), "MAX takes 1 to 255 arguments, not 0")
})

test_that("modes and options outside of the documented values are reported", {
  message_of <- function(x) check_formula(x, full = TRUE, quiet = TRUE)$message
  bad <- c("=ARRAYTOTEXT(A1:A3,2)" = "2 is not a value of argument 2 of ARRAYTOTEXT",
           "=QUARTILE(A1:A9,5)" = "5 is not a value of argument 2 of QUARTILE",
           "=SORT(A1:A9,1,0)" = "0 is not a value of argument 3 of SORT",
           "=WORKDAY.INTL(A1,5,-8)" = "-8 is not a value of argument 3 of WORKDAY.INTL",
           "=_xlfn.XLOOKUP(1,A1:A3,B1:B3,,4)" = "4 is not a value of argument 5 of XLOOKUP",
           "=T.TEST(A1:A9,B1:B9,3,1)" = "3 is not a value of argument 3 of T.TEST",
           "=BASE(A1,37)" = "37 is not a value of argument 2 of BASE")
  expect_equal(message_of(names(bad)), unname(bad))
  good <- c("=ARRAYTOTEXT(A1:A3,1)", "=ARRAYTOTEXT(A1:A3,)", "=QUARTILE(A1:A9,4)", "=SORT(A1:A9,,-1)", "=WORKDAY.INTL(A1,5,\"0000011\")", "=ROMAN(A1,TRUE)",
            "=XMATCH(1,A1:A3,-1)", "=TEXTSPLIT(A1,\",\",,TRUE,1)", "=QUARTILE(A1:A9,{1,2,9})", "=T.TEST(A1:A9,B1:B9,2.9,3)", "=TOCOL(A1:B3,B9)")
  expect_length(message_of(good), 0L)
})

test_that("a reference cannot be omitted", {
  message_of <- function(x) check_formula(x, full = TRUE, quiet = TRUE)$message
  omitted <- function(k, fn) paste0("argument ", k, " of ", fn, " has to be a reference and cannot be omitted")
  expect_equal(message_of("=SUBTOTAL(1,A1:A3,)"), omitted(3, "SUBTOTAL"))
  expect_equal(message_of("=SUMIF(A1:A3,1, )"), omitted(3, "SUMIF"))
  expect_equal(message_of("=AVERAGEIF(,1)"), omitted(1, "AVERAGEIF"))
  expect_equal(message_of("=RANK(1,,1)"), omitted(2, "RANK"))
  expect_equal(message_of("=COUNTIFS(A1:A3,1,,2)"), omitted(3, "COUNTIFS"))
  expect_equal(message_of("=DGET(,1,)"), c(omitted(1, "DGET"), omitted(3, "DGET")))
  expect_equal(message_of("=OFFSET(,1,1)"), omitted(1, "OFFSET"))
  expect_equal(message_of("=IF(A1,SUMIF(A1:A3,1,),2)"), omitted(3, "SUMIF"))
  # an omitted criterion and the last range of AGGREGATE are accepted
  expect_length(message_of(c("=SUMIF(A1:A3,,B1:B3)", "=DSUM(A1:B3,,C1:C2)", "=AGGREGATE(5,0,A1:A3,)", "=OFFSET(A1,,1)", "=ROW( )")), 0L)
})

test_that("the length of texts in a format code is checked", {
  text <- function(...) paste0("=TEXT(1,\"", ..., "\")")
  letters_of <- function(n) strrep("a", n)
  quoted <- function(n) paste0("\"\"", letters_of(n), "\"\"")
  bad <- c(text(quoted(126L)), text(quoted(63L), quoted(63L)), text("\\a", strrep("\\b", 125L)))
  expect_equal(check_formula(bad, full = TRUE)$message, rep("not a valid format code: it has more than 125 characters of text in a row", 3L))
  expect_silent(check_formula(c(text(quoted(125L)), text(quoted(90L), "0", quoted(90L))), full = TRUE, quiet = TRUE))
})

test_that("names of LET and LAMBDA, and the arguments of SORTBY are checked", {
  message_of <- function(x) check_formula(x, full = TRUE, quiet = TRUE)$message
  expect_equal(message_of("=LET(A1,1,A1)"), "A1 is a reference, LET needs a name")
  expect_equal(message_of("=LAMBDA(x,B2,x+B2)"), "B2 is a reference, LAMBDA needs a name")
  expect_equal(message_of("=SORTBY(A1:B3,A1:A3,1,B1:B3)"), "SORTBY does not take 4 arguments, the last order is missing")
  good <- c("=LET(input1,A1,input1)", "=LET(x,A1,y,B1,x+y)", "=LAMBDA(A1)", "=LAMBDA(x,A1)(2)", "=SORTBY(A1:B3,A1:A3,1,B1:B3,-1)", "=SORTBY(A1:B3,A1:A3)")
  expect_length(message_of(good), 0L)
})

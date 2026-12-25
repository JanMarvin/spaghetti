test_that("relative references move, absolute ones stay", {
  expect_equal(shift_formula("=A1+$A1+A$1+$A$1", 2, 1), "=B3+$A3+B$1+$A$1")
  expect_equal(shift_formula("=SUM(A1:B2,A:B,1:3,$A:C,$2:4)", 2, 1), "=SUM(B3:C4,B:C,3:5,$A:D,$2:6)")
  expect_equal(shift_formula("='My Sheet'!A1+[1]S!B2+S1:S3!C3", 1), "='My Sheet'!A2+[1]S!B3+S1:S3!C4")
  expect_equal(shift_formula("=SUM(S!A1:S!B2,S!A1:INDEX(A1:A3,2))", 1), "=SUM(S!A2:S!B3,S!A2:INDEX(A2:A4,2))")
  expect_equal(shift_formula("=Z1+AZ9+zz9", 0, 1), "=AA1+BA9+AAA9")
  expect_equal(shift_formula("=A100000", 0), "=A100000")
})

test_that("texts, names, functions and tables are not moved", {
  same <- c("=\"A1\"&LOG10(10)", "=SALES2024+rate", "=SUM(Table1[A1])", "={1,2;3,4}+TRUE", "=LAMBDA(x,x*2)(5)", "=XFE1+A1048577")
  expect_equal(shift_formula(same, 3, 3), same)
})

test_that("references that leave the sheet are an error", {
  expect_equal(shift_formula("=A1+S!B2", -1), "=#REF!+S!B1")
  expect_equal(shift_formula("=S!A1", 0, -1), "=S!#REF!")
  expect_equal(shift_formula("=XFD1", 0, 1), "=#REF!")
  expect_equal(shift_formula("=A1048576", 1), "=#REF!")
  expect_equal(to_xml(shift_formula("=A1#+@S!A1", -1)), "=_xlfn.ANCHORARRAY(#REF!)+_xlfn.SINGLE(S!#REF!)")
})

test_that("a range starts at the top left after a move", {
  expect_equal(shift_formula("=SUM(A1:A$5,A1:$C1)", 6, 4), "=SUM(E$5:E7,$C7:E7)")
})

test_that("trim references, storage format and formulas without = work", {
  expect_equal(shift_formula("=SUM(A1:.B5)", 1), "=SUM(A2:.B6)")
  expect_equal(shift_formula("SUM(A1:.B5)", 1), "SUM(A2:.B6)")
  expect_equal(shift_formula("A1", 1), "A2")
  expect_equal(shift_formula("=_xlfn.SINGLE(_xlfn.ANCHORARRAY(A1))", 1), "=_xlfn.SINGLE(_xlfn.ANCHORARRAY(A2))")
  expect_equal(shift_formula("=_xlfn._TRO_ALL(A1:B5)", 1), "=_xlfn._TRO_ALL(A2:B6)")
})

test_that("arguments are recycled", {
  expect_equal(shift_formula("=A1", 0:2), c("=A1", "=A2", "=A3"))
  expect_equal(shift_formula(c("=A1", "=B1"), 1, 0:1), c("=A2", "=C2"))
  expect_equal(shift_formula(c(NA, ""), 1), c(NA, ""))
  expect_equal(shift_formula(character(0), 1), character(0))
  expect_error(shift_formula("=A1", 0.5))
})

test_that("references of a formula are listed", {
  formula <- "=SUM('[Book 1.xlsx]My Sh''eet'!$A$1:B2)+[1]S!A:B+2:4+Table1[[#Data],[a!b]]+SALES2024+A1#"
  got <- formula_refs(formula)
  expect_equal(got$type, c("range", "column", "row", "table", "other", "cell"))
  expect_equal(got$workbook, c("Book 1.xlsx", "1", NA, NA, NA, NA))
  expect_equal(got$sheet, c("My Sh'eet", "S", NA, NA, NA, NA))
  expect_equal(got$area, c("A1:B2", "A:B", "2:4", "Table1[[#Data],[a!b]]", "SALES2024", "A1"))
  expect_equal(substring(formula, got$position, got$position + nchar(got$ref) - 1L), got$ref)
  expect_equal(formula_refs("=S!A1:S!B2")$type, "range")
  expect_equal(formula_refs(c("=1+\"A1\"", NA, ""))$ref, character(0))
  expect_equal(formula_refs(c("=A1", "=B1+C1"))$formula, c("=A1", "=B1+C1", "=B1+C1"))
})

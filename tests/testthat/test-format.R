test_that("a long formula is indented", {
  expect_equal(
    format_formula("=IF(ISNA(VLOOKUP(A2,B!$A$2:$D$9,4,FALSE)),\"not found\",SUM(A1:A3)*2)", width = 40),
    "=IF(\n  ISNA(\n    VLOOKUP(A2, B!$A$2:$D$9, 4, FALSE)\n  ),\n  \"not found\",\n  SUM(A1:A3) * 2\n)"
  )
  expect_equal(format_formula("=IF(A1>1,SUM(A1:A3),0)", width = 12, indent = 4), "=IF(\n    A1 > 1,\n    SUM(\n        A1:A3\n    ),\n    0\n)")
  expect_equal(format_formula("=IF(A1>1,2,3)"), "=IF(A1 > 1, 2, 3)")
  expect_equal(format_formula("=IF(A1>1,\n  2,\n  3)", width = Inf), "=IF(A1 > 1, 2, 3)")
})

test_that("pairs of arguments stay together", {
  expect_equal(format_formula("=LET(net,SUM(B2:B9),tax,net*0.19,net+tax)", width = 20), "=LET(\n  net, SUM(B2:B9),\n  tax, net * 0.19,\n  net + tax\n)")
  expect_equal(format_formula("=SUMIFS(F:F,A:A,A2,B:B,\">=\"&C1)", width = 20), "=SUMIFS(\n  F:F,\n  A:A, A2,\n  B:B, \">=\" & C1\n)")
})

test_that("a long calculation is broken in front of the operators", {
  expect_equal(format_formula("=SUM(A1:A9)*2+SUM(B1:B9)/3-1", width = 18), "=SUM(A1:A9) * 2\n+ SUM(B1:B9) / 3\n- 1")
  expect_equal(format_formula("=A1<>B1", width = 3), "=A1\n<> B1")
})

test_that("blanks with a meaning and constants are kept", {
  same <- c("=SUM(A1:A3 A2:B2)", "=SUM((A1:A2, B1) A:A)", "=-(1 - 2) * -3^2", "=IF(, 1, )", "=NOW()", "=\"a,  b\" & 'my  sheet'!A1", "={1,2;3,4}", "=@A1:A3 + B2#",
            "=T1[[#All],[a  b]]", "=A1% + 1", "=LAMBDA(x, x + 1)(2)", "=A1.:.B3", "=-A1")
  expect_equal(format_formula(same), same)
  expect_equal(format_formula(c("SUM(A1)", NA, "")), c("SUM(A1)", NA, ""))
  expect_equal(format_formula("=SUM(1,5;2)", dec = ","), "=SUM(1,5; 2)")
})

test_that("the storage format is indented, too", {
  f <- "=LET(x,FILTER(A1:A9,B1:B9>5),SUM(x))"
  expect_equal(gsub("[[:space:]]", "", format_formula(to_xml(f), width = 20)), to_xml(f))
  expect_equal(from_xml(format_formula(to_xml(f), width = 20)), format_formula(f, width = 20))
})

test_that("a formula that cannot be indented is returned", {
  for (f in c("=SUM(A1", "=SUM(A1))")) {
    expect_warning(res <- format_formula(f), "brackets do not match")
    expect_equal(res, f)
  }
  f <- paste0("=", strrep("SUM(", 60L), paste(rep("A1", 2000L), collapse = ","), strrep(")", 60L))
  expect_warning(res <- format_formula(f), "8192")
  expect_equal(res, f)
})

# Check a formula for unknown function names and other problems

Tokenises a formula and reports any function names that are not in the
function registry, with spelling suggestions for likely typos. With
`full = TRUE` the formula is also checked for problems that make
spreadsheet software reject it or return an error.

## Usage

``` r
check_formula(formula, locale = NULL, full = FALSE, quiet = FALSE, dec = NULL)
```

## Arguments

- formula:

  Character scalar or vector of formulas, with or without leading `=`.

- locale:

  Locale code or NULL. When set, localised names are translated before
  checking.

- full:

  Logical. If `TRUE`, run all checks instead of only looking for unknown
  function names.

- quiet:

  Logical. If `TRUE`, there is no message for formulas without a
  finding.

- dec:

  Decimal mark of the numbers in the formula, `"."` or `","`. NULL takes
  the one of the language. With a decimal comma arguments are separated
  by `;`.

## Value

A data frame with columns `formula`, `fn`, `suggestion`. `fn` is the
unknown function name. `suggestion` is a comma-separated string of close
matches, or `NA` if no suggestion was found. With `full = TRUE` there
are three more columns: `position`, the position of the finding in
`formula` in characters, `type` (see above) and `message`. `fn` and
`suggestion` are `NA` for all types but `"function"`. Returns an empty
data frame (invisibly) if no issues are found.

## Details

Unlike
[`to_xml()`](https://janmarvin.github.io/spaghetti/reference/to_xml.md),
this does not translate — it is a pure linting pass.

The full check reports these types:

- `"function"`: unknown function name.

- `"bracket"`: missing or extra `(`, `[` or `{`, or empty brackets.

- `"quote"`: unclosed text or quoted sheet name.

- `"text"`: a text constant with more than 4095 characters, or 255 in a
  formula in storage format, where `_LONGTEXT` holds the pieces of it.

- `"syntax"`: empty formula, operator without operand, a number or text
  next to another operand without operator, or `;` where the argument
  separator is `,`.

- `"arguments"`: wrong number of arguments. Functions without a
  documented number of arguments are not checked.

- `"value"`: a constant outside of the documented values of an argument.
  Only constants written in the formula are checked.

- `"format"`: a format code in `TEXT` that gives an error in every
  language: an unclosed text or bracket, more than four sections, a
  missing character at the end, more than 125 characters of text in a
  row, or `@`, `/`, digits and conditions where they are not allowed.
  Letters of dates and times depend on the language and are not checked.

- `"array"`: rows of an array constant differ in length (only for
  formulas with `,` as argument separator).

- `"nesting"`: more than 64 levels of nested functions.

- `"eta"`: in a formula in storage format, a built-in function passed as
  a value without `_xleta.`.

- `"reference"`: a reference beyond the last cell, `XFD1048576`. Without
  `$`, a text such as `XFE1` can be a defined name and the message says
  so. Names of four or more letters followed by digits are not reported.
  Also a constant or a calculation where a function needs a reference,
  such as `COUNTIF(A1:A3*2, 1)`, or an omitted one, such as
  `SUBTOTAL(1, A1:A3, )`, which makes a file in need of repair. `#REF!`
  is accepted, other errors such as `#N/A` are not.

Names bound by `LET` or `LAMBDA` and the `_TRO_` functions of the
storage format are not reported as unknown when `full = TRUE`.

Arguments and constants are not checked in a formula with missing or
extra brackets or unclosed quotes.

## Examples

``` r
check_formula("=SUIM(A1:A10)")          # typo: SUIM -> SUM
#>         formula   fn     suggestion
#> 1 =SUIM(A1:A10) SUIM SUM, DSUM, SIN
check_formula("=VLOKUP(A1,B:B,2,0)")    # typo: VLOKUP -> VLOOKUP
#>               formula     fn               suggestion
#> 1 =VLOKUP(A1,B:B,2,0) VLOKUP VLOOKUP, HLOOKUP, LOOKUP
check_formula(c("=SUM(A1)", "=FLITER(A1:A10,B1:B10>0)"))
#>                    formula     fn            suggestion
#> 1 =FLITER(A1:A10,B1:B10>0) FLITER FILTER, FISHER, FIXED

check_formula("=IF(A1>0, ROUND(A1), 0", full = TRUE)
#>                  formula   fn suggestion position    type     message
#> 1 =IF(A1>0, ROUND(A1), 0 <NA>       <NA>        2 bracket missing ')'
check_formula(c("=WEEKNUM(A1,22)", "=A1+"), full = TRUE)
#>           formula   fn suggestion position   type
#> 1 =WEEKNUM(A1,22) <NA>       <NA>       13  value
#> 2            =A1+ <NA>       <NA>        4 syntax
#>                                      message
#> 1 22 is not a value of argument 2 of WEEKNUM
#> 2                  missing operand after '+'
```

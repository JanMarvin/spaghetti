
<!-- README.md is generated from README.Rmd. Please edit that file -->

# spaghetti

<!-- badges: start -->

[![R-CMD-check](https://github.com/JanMarvin/spaghetti/actions/workflows/R-CMD-check.yaml/badge.svg)](https://github.com/JanMarvin/spaghetti/actions/workflows/R-CMD-check.yaml)
[![Codecov test
coverage](https://codecov.io/gh/JanMarvin/spaghetti/graph/badge.svg)](https://app.codecov.io/gh/JanMarvin/spaghetti)
[![spaghetti status
badge](https://janmarvin.r-universe.dev/spaghetti/badges/version)](https://janmarvin.r-universe.dev/spaghetti)
<!-- badges: end -->

Bidirectional translator between Excel user-facing formulas (as seen in
the formula bar) and the OOXML storage format (as found inside `.xlsx`
XML).

**Key features:**

- Automatic prefix injection (`_xlfn.`, `_xlws.`, `_xlpm.`) for Excel 365+ functions
- Spill operator (`#`) and implicit intersection (`@`) translation
- LAMBDA and LET parameter scoping with `_xlpm.` prefixes
- Localised formula support (translate between languages)
- Vectorized — works with single formulas or character vectors
- Formula linting with spelling suggestions for typos
- Move formulas to other cells and list the cells they refer to

## Why does this exist?

When you write a formula with `openxlsx2::wb_add_formula()`, the string
goes directly into the XML. Excel 365 functions like `LAMBDA`,
`XLOOKUP`, `FILTER`, or `SEQUENCE` need namespace prefixes in storage
that you never type in the formula bar:

| You type                      | XML must contain                           |
|-------------------------------|--------------------------------------------|
| `=SEQUENCE(10)`               | `=_xlfn.SEQUENCE(10)`                      |
| `=FILTER(A1:A10, B1:B10>5)`   | `=_xlfn._xlws.FILTER(A1:A10, B1:B10>5)`    |
| `=LAMBDA(x, x * 2)`           | `=_xlfn.LAMBDA(_xlpm.x, _xlpm.x * 2)`      |
| `=GROUPBY(A2:A9, B2:B9, SUM)` | `=_xlfn.GROUPBY(A2:A9, B2:B9, _xleta.SUM)` |
| `=LEN("...")`, more than 255 characters | `=LEN(_xlfn._LONGTEXT("...", "..."))` |
| `=SUM(A1#)`                   | `=SUM(_xlfn.ANCHORARRAY(A1))`              |

Without the prefixes the formula opens as `#NAME?` in Excel. `spaghetti`
handles the translation so you don’t have to remember the rules.

## Installation

Via remotes:

``` r
# install.packages("remotes")
remotes::install_github("JanMarvin/spaghetti")
```

Via r-universe:

``` r
install.packages('spaghetti', repos = c('https://janmarvin.r-universe.dev', 'https://cloud.r-project.org'))
```

## Quick start

``` r
library(spaghetti)

# Single formula
to_xml("=SEQUENCE(10)")
#> [1] "=_xlfn.SEQUENCE(10)"

# Vector of formulas - same function!
to_xml(c(
  "=SEQUENCE(10)",
  "=FILTER(A1:A10, B1:B10 > 5)",
  "=SUM(A1#)"
))
#> [1] "=_xlfn.SEQUENCE(10)"                    
#> [2] "=_xlfn._xlws.FILTER(A1:A10, B1:B10 > 5)"
#> [3] "=SUM(_xlfn.ANCHORARRAY(A1))"

# Round-trip with localisation
from_xml("=_xlfn.SEQUENCE(10)", locale = "de")
#> [1] "=SEQUENZ(10)"
```

## Usage with openxlsx2

### Example 1 — Dynamic array formulas (SEQUENCE, UNIQUE, XLOOKUP)

The most common pain point: Excel 365 functions that return spilled
arrays. Write them in plain formula-bar syntax; `to_xml()` adds the
required prefixes before handing off to openxlsx2. Works with both
single formulas and vectors.

``` r
library(spaghetti)
library(openxlsx2)

# Some data to work with
products <- data.frame(
  id    = c(3, 1, 2, 1, 3, 2),
  name  = c("Apple", "Banana", "Cherry", "Banana", "Apple", "Cherry"),
  sales = c(120, 85, 200, 95, 110, 175)
)

wb <- wb_workbook() |>
  wb_add_worksheet("Data") |>
  wb_add_data(x = products, dims = "A1")

# UNIQUE + SORT: deduplicated sorted product list spilling from E2
wb <- wb |>
  wb_add_data(
    dims = "E1", x = "Unique Products"
  ) |>
  wb_add_formula(
    dims = "E2",
    x = to_xml("=UNIQUE(SORT(B2:B7))"),
    cm = TRUE
  )

# MAP: identical to =SUMIF(B2:B7, E2#, C2:C7) just showing some modern functions
# ref. to_xml() works with single formulas or vectors
wb <- wb |>
  wb_add_data(
    dims = "F1", x = "Total Sales"
  ) |>
  wb_add_formula(
    dims = "F2",
    x = to_xml("=MAP(E2#, LAMBDA(p, SUM((B2:B7=p)*C2:C7)))"),
    cm = TRUE
  )

if (interactive()) wb$open()
```

### Example 2 — LAMBDA and LET for reusable logic

`LAMBDA` parameters need an additional `_xlpm.` prefix inside the XML —
something that’s nearly impossible to remember manually.

``` r
library(spaghetti)
library(openxlsx2)

# Temperature conversion table
temps_f <- data.frame(city = c("Berlin", "Paris", "Oslo"),
                      temp_f = c(35.6, 42.8, 28.4))

wb <- wb_workbook() |>
  wb_add_worksheet("Weather") |>
  wb_add_data(x = temps_f, dims = "A1")

# Column header
wb <- wb_add_data(wb, x = "Temp °C", dims = "C1")

# LAMBDA applied inline to each row with to_xml()
# to_xml() handles character vectors directly
formulas_lambda <- to_xml(
  sprintf(
    "=LAMBDA(f, (f - 32) * 5/9)(B%s)",
    2:4
  )
)

wb <- wb_add_formula(wb, dims = "C2", x = formulas_lambda, cm = TRUE)


# LET: named intermediate variables for a more complex calculation
# Wet-bulb temperature approximation — readable formula using LET
let <- paste0(
    "=LET(",
    "tc, (B%s-32)*5/9, ",        # Celsius
    "rh, 0.6, ",                 # assume 60% relative humidity
    "tc * ATAN(0.151977 * (rh * 100 + 8.313659) ^ 0.5)",
    ")"
)
formulas_let <- to_xml(
  sprintf(let, 2:4)
)

wb <- wb_add_data(wb, x = "Wet Bulb °C", dims = "D1") |>
  wb_add_formula(
    dims = "D2",
    x = formulas_let,
    cm = TRUE
  )

if (interactive()) wb$open()
```

### Example 3 — Reading back OOXML formulas and translating for display

When you load an existing `.xlsx` with `wb_to_df(show_formula = TRUE)`
or inspect `wb$worksheets`, the formulas come back in OOXML storage
format with all prefixes intact. `from_xml()` strips them back to
readable form — useful for auditing, diffing, or displaying formulas to
users.

``` r
library(spaghetti)
library(openxlsx2)

# Simulate loading an .xlsx that was originally saved by Excel
# (it will have all the _xlfn. prefixes already present)
wb <- wb_workbook() |>
  wb_add_worksheet("Report") |>
  wb_add_data(x = data.frame(x = 1:10, y = rnorm(10)), dims = "A1") |>
  wb_add_formula(dims = "C2", x = to_xml("=SEQUENCE(5)"), cm = TRUE) |>
  wb_add_formula(dims = "D2", x = to_xml("=XLOOKUP(C2#, A2:A11, B2:B11)"), cm = TRUE)

# Read back the raw formula strings as stored in the XML
raw_formulas <- wb_to_df(wb, dims = "C2:D2", show_formula = TRUE, col_names = FALSE)

# The formulas come back with prefixes — not user-friendly
# C2: =_xlfn.SEQUENCE(5)
# D2: =_xlfn.XLOOKUP(_xlfn.ANCHORARRAY(C2), A2:A11, B2:B11)

# Translate the whole data frame of formula strings back to readable form
readable <- as.data.frame(lapply(raw_formulas, function(col) {
  ifelse(is_ooxml(col), from_xml(col), col)
}))

# C2: =SEQUENCE(5)
# D2: =XLOOKUP(C2#, A2:A11, B2:B11)
print(readable)
#>              C                             D
#> 1 =SEQUENCE(5) =XLOOKUP(C2#, A2:A11, B2:B11)

# Bonus: translate to German for a localised formula audit report
readable_de <- as.data.frame(lapply(raw_formulas, function(col) {
  ifelse(is_ooxml(col), from_xml(col, locale = "de"), col)
}))
# D2: =XVERWEIS(C2#, A2:A11, B2:B11)
print(readable_de)
#>             C                              D
#> 1 =SEQUENZ(5) =XVERWEIS(C2#; A2:A11; B2:B11)
```

## Core functions

| Function | Direction | Description |
|----|----|----|
| `to_xml(formula, locale)` | Excel → OOXML | Add `_xlfn.`, `_xlws.`, `_xlpm.` prefixes. Handles both single strings and character vectors. |
| `from_xml(formula, locale)` | OOXML → Excel | Strip all prefixes. Handles both single strings and character vectors. |
| `is_ooxml(formula)` | — | Detect whether a formula is already prefixed |
| `function_prefix(fn)` | — | Check which tier a function name falls into |
| `supported_locales()` | — | List available locale codes |
| `check_formula(formula, locale, full)` | — | Lint formulas for unknown function names with spelling suggestions and, with `full = TRUE`, other problems |
| `shift_formula(formula, rows, cols)` | — | Move the relative references of a formula, e.g. to fill it down |
| `formula_refs(formula)` | — | List the cells, ranges and tables a formula refers to |
| `format_formula(formula, width)` | — | Indent a long formula over several lines, or put it back on one |
| `xlex(formula)` | — | Show the tokens of a formula as a tree |

## Filling and auditing formulas

`shift_formula()` moves the relative references of a formula, as copying
a cell does. Rows and columns are vectorized, so one formula fills a
column:

``` r
shift_formula("=XLOOKUP(A2,$E$2:$E$9,F$2:F$9)", rows = 0:2)
#> [1] "=XLOOKUP(A2,$E$2:$E$9,F$2:F$9)" "=XLOOKUP(A3,$E$2:$E$9,F$2:F$9)"
#> [3] "=XLOOKUP(A4,$E$2:$E$9,F$2:F$9)"
```

`formula_refs()` lists what a formula refers to:

``` r
formula_refs("=SUM('My Sheet'!A1:B5)*$C$1+SUM(Table1[Sales])")[, -1]
#>   position              ref workbook    sheet          area  type
#> 1        6 'My Sheet'!A1:B5     <NA> My Sheet         A1:B5 range
#> 2       24             $C$1     <NA>     <NA>            C1  cell
#> 3       33    Table1[Sales]     <NA>     <NA> Table1[Sales] table
```

## Indenting formulas

Long formulas are often written on a single line. `format_formula()` breaks them
and keeps their value:

``` r
cat(format_formula("=IF(ISNA(VLOOKUP(A2,Prices!A:D,4,FALSE)),\"not found\",LET(net,VLOOKUP(A2,Prices!A:D,4,FALSE),net*1.19))", width = 60))
#> =IF(
#>   ISNA(VLOOKUP(A2, Prices!A:D, 4, FALSE)),
#>   "not found",
#>   LET(net, VLOOKUP(A2, Prices!A:D, 4, FALSE), net * 1.19)
#> )
```

## Localisation

`openxlsx2` only accepts English function names. If you have formulas
authored in a localised application (e.g. German `SUMMEWENN` instead of
`SUMIF`), pass the `locale` argument to `to_xml()` to translate first.

The decimal mark does not depend on the language of the functions. English
formulas with a decimal comma need no setup:

``` r
to_xml("=SUM(1,5;2)", dec = ",")
#> [1] "=SUM(1.5,2)"
from_xml("=SUM({1.5,2;3,4})", dec = ",")
#> [1] "=SUM({1,5\\2;3\\4})"
```

**Setup required**: run `setup_terminology()` once per machine to
download the function-name translation data. Without that, locale calls
will error.

``` r
# German formula → OOXML (translates SUMMEWENNS, SVERWEIS, etc.)
to_xml("=SUMMEWENNS(C2:C10; A2:A10; \"Berlin\")", locale = "de")
#> [1] "=SUMIFS(C2:C10, A2:A10, \"Berlin\")"

round_trip("=SUMMEWENNS(C2:C10; A2:A10; \"Berlin\")", locale = "de", out_locale = "es")
#> $xml
#> [1] "=SUMIFS(C2:C10, A2:A10, \"Berlin\")"
#> 
#> $formula
#> [1] "=SUMAR.SI.CONJUNTO(C2:C10; A2:A10; \"Berlin\")"
```

Decimal commas, array constants, `TRUE` and `FALSE` and, for `de`, `es`, `fr`, `it` and `nl`, error
constants are translated too: `=SI(A1=#VALEUR!;1,5;2)` is stored as
`=IF(A1=#VALUE!,1.5,2)`.

Supported locales: `de`, `fr`, `es`, `it`, `nl`, `pt`, `pl`, `sv`,
others …

## Formula linting

`check_formula()` validates function names and suggests corrections for
typos:

``` r
# Catch typos before they become #NAME? errors
check_formula("=SUIM(A1:A10)")
#>         formula   fn     suggestion
#> 1 =SUIM(A1:A10) SUIM SUM, DSUM, SIN

check_formula(c(
  "=VLOKUP(A1, B:C, 2, 0)",
  "=FLITER(A1:A10, B1:B10 > 0)"
))
#>                       formula     fn               suggestion
#> 1      =VLOKUP(A1, B:C, 2, 0) VLOKUP VLOOKUP, HLOOKUP, LOOKUP
#> 2 =FLITER(A1:A10, B1:B10 > 0) FLITER    FILTER, FISHER, FIXED

# Works with localised formulas too
check_formula("=SUMMEWENNS(C2:C10; A2:A10; \"Berlin\")", locale = "de")
#> No unknown functions found.
```

With `full = TRUE` brackets, quotes, the number of arguments, documented
values of constant arguments and more are checked too, each finding with its
position in the formula:

``` r
check_formula(c("=WEEKNUM(A1,22)", "=A1+"), full = TRUE)
#>           formula   fn suggestion position   type
#> 1 =WEEKNUM(A1,22) <NA>       <NA>       13  value
#> 2            =A1+ <NA>       <NA>        4 syntax
#>                                      message
#> 1 22 is not a value of argument 2 of WEEKNUM
#> 2                  missing operand after '+'
```

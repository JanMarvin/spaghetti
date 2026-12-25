# Move the references of a formula

Moves every relative reference by a number of rows and columns, as if
the formula was copied to another cell. Parts with `$`, texts, names,
functions and references to tables stay as they are.

## Usage

``` r
shift_formula(formula, rows = 0L, cols = 0L)
```

## Arguments

- formula:

  Character vector of formulas, with or without leading `=`.

- rows, cols:

  Integer vectors. Number of rows and columns to move, negative to move
  up or left.

## Value

Character vector of formulas.

## Details

The function works on formulas in user-facing and in storage format. A
reference that is moved off the sheet becomes `#REF!`.

`formula`, `rows` and `cols` are recycled to the same length, so a
single formula can be filled down with `rows = 0:9`.

## See also

[`formula_refs()`](https://janmarvin.github.io/spaghetti/reference/formula_refs.md)

## Examples

``` r
shift_formula("=A1*$B$1", rows = 1)
#> [1] "=A2*$B$1"
# fill down
shift_formula("=SUM(A2:C2)/D$1", rows = 0:3)
#> [1] "=SUM(A2:C2)/D$1" "=SUM(A3:C3)/D$1" "=SUM(A4:C4)/D$1" "=SUM(A5:C5)/D$1"
# fill to the right
shift_formula("=SUM(A$2:A$9)", cols = 0:2)
#> [1] "=SUM(A$2:A$9)" "=SUM(B$2:B$9)" "=SUM(C$2:C$9)"
shift_formula("=A1+1", rows = -1)
#> [1] "=#REF!+1"
```

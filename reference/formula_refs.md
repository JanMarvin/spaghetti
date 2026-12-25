# List the references of a formula

Finds the cells, ranges and tables that a formula refers to. References
that are created by a function, such as `INDIRECT()` or `OFFSET()`, and
defined names are not listed.

## Usage

``` r
formula_refs(formula)
```

## Arguments

- formula:

  Character vector of formulas, with or without leading `=`, in
  user-facing or in storage format.

## Value

A data frame with one row per reference:

- `formula`: the formula.

- `position`: position of the reference in `formula` in characters.

- `ref`: the reference as written, including the sheet.

- `workbook`, `sheet`: file and sheet, without quotes. `NA` if the
  reference has none. Linked files are often stored as a number.

- `area`: the reference without workbook, sheet and `$`. For a table it
  includes the name of the table.

- `type`: `"cell"`, `"range"`, `"column"`, `"row"`, `"table"`, or
  `"other"` for a deleted cell (`Sheet1!#REF!`) and for a text such as
  `SALES2024` that is beyond the last cell and can only be a name.

## See also

[`shift_formula()`](https://janmarvin.github.io/spaghetti/reference/shift_formula.md)

## Examples

``` r
formula_refs("=SUM(A1:B5)*$C$1+Sheet2!D4")
#>                      formula position       ref workbook  sheet  area  type
#> 1 =SUM(A1:B5)*$C$1+Sheet2!D4        6     A1:B5     <NA>   <NA> A1:B5 range
#> 2 =SUM(A1:B5)*$C$1+Sheet2!D4       13      $C$1     <NA>   <NA>    C1  cell
#> 3 =SUM(A1:B5)*$C$1+Sheet2!D4       18 Sheet2!D4     <NA> Sheet2    D4  cell
formula_refs(c("=VLOOKUP(A1,'My Sheet'!B:D,2,0)", "=SUM(Table1[Sales])"))
#>                           formula position            ref workbook    sheet
#> 1 =VLOOKUP(A1,'My Sheet'!B:D,2,0)       10             A1     <NA>     <NA>
#> 2 =VLOOKUP(A1,'My Sheet'!B:D,2,0)       13 'My Sheet'!B:D     <NA> My Sheet
#> 3             =SUM(Table1[Sales])        6  Table1[Sales]     <NA>     <NA>
#>            area   type
#> 1            A1   cell
#> 2           B:D column
#> 3 Table1[Sales]  table
```

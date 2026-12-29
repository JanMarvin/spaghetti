# Indent a formula over several lines

Formulas are often written on a single line. `format_formula()` breaks
one that is too long: every argument goes on its own line and nested
functions are indented. What fits on a line stays on one. Line breaks
and blanks between the parts of a formula have no meaning, so the result
can be written to a workbook and gives the same value.

## Usage

``` r
format_formula(formula, width = 80, indent = 2, locale = NULL, dec = NULL)
```

## Arguments

- formula:

  Character vector of formulas, with or without leading `=`, in
  user-facing or in storage format.

- width:

  Number of characters per line to aim for. `Inf` puts the formula on a
  single line.

- indent:

  Number of blanks for each level.

- locale:

  Locale code or NULL. When set, localised names are translated before
  checking.

- dec:

  Decimal mark of the numbers in the formula, `"."` or `","`. NULL takes
  the one of the language. With a decimal comma arguments are separated
  by `;`.

## Value

Character vector of formulas, with `"\n"` between the lines. In a
workbook the cell needs wrapped text only if the formula itself is
shown.

## Details

- Names and values of `LET()`, and pairs of arguments in `IFS()`,
  `SWITCH()`, `SUMIFS()` and similar functions stay together.

- Long calculations are broken in front of the operator that is
  evaluated last.

- Texts, references and array constants are not changed. The blank
  between two ranges, which is their intersection, is kept.

- Existing line breaks and blanks are replaced, so the result does not
  depend on how the formula was written.

A formula with missing or extra brackets is returned as it is, with a
warning. So is one that has more than 8192 characters once it is
indented.

## See also

[`xlex()`](https://janmarvin.github.io/spaghetti/reference/xlex.md) for
the structure of a formula.

## Examples

``` r
f <- paste0(
  "=IF(ISNA(VLOOKUP(A2,Prices!$A$2:$D$500,4,FALSE)),\"not found\",",
  "IF(B2>100,VLOOKUP(A2,Prices!$A$2:$D$500,4,FALSE)*0.9,",
  "VLOOKUP(A2,Prices!$A$2:$D$500,4,FALSE)))"
)
cat(format_formula(f))
#> =IF(
#>   ISNA(VLOOKUP(A2, Prices!$A$2:$D$500, 4, FALSE)),
#>   "not found",
#>   IF(
#>     B2 > 100,
#>     VLOOKUP(A2, Prices!$A$2:$D$500, 4, FALSE) * 0.9,
#>     VLOOKUP(A2, Prices!$A$2:$D$500, 4, FALSE)
#>   )
#> )
cat(format_formula("=LET(net,SUM(B2:B9),tax,net*0.19,net+tax)", width = 20))
#> =LET(
#>   net, SUM(B2:B9),
#>   tax, net * 0.19,
#>   net + tax
#> )
# back to a single line
format_formula("=SUM(\n  A1:A3,\n  5\n)", width = Inf)
#> [1] "=SUM(A1:A3, 5)"
```

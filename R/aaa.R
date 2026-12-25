# R/aaa.R
# This file is intentionally named aaa.R so it is sourced first
# (R loads R/ files in alphabetical order).
# It creates the shared package environment that registry.R and
# locales.R both write into at parse time.

#' @keywords internal
.spaghetti_env <- new.env(parent = emptyenv())

# Locale codes whose formula syntax uses ";" as the argument separator
# (because "," is the decimal separator). Lower-cased; matched against
# tolower(substring(locale, 1, 2)) so multi-segment codes like "de-DE"
# resolve correctly.
.spaghetti_env$SEMICOLON_LOCALES <- c(
  "af", "sq", "am", "ar", "hy", "as", "az", "be", "bs", "bg", "ca", "hr",
  "cs", "da", "nl", "et", "fi", "fr", "gl", "ka", "de", "el", "hu", "is",
  "it", "lv", "lt", "lb", "mk", "no", "pl", "pt", "ro", "ru", "sr", "sk",
  "sl", "es", "sv", "tr", "uk", "vi"
)

# Languages with a decimal comma that separate the columns of an array constant
# by a dot, {1,5.2;3.4}. The others have a backslash, {1,5\2;3\4}.
.spaghetti_env$ARRAY_DOT_LOCALES <- c("de", "fr")

# Error constants in other languages, by the form that is stored. Newer errors
# such as #SPILL! are not entered in formulas.
.spaghetti_env$ERRORS <- list(
  de = c("#NULL!" = "#NULL!", "#DIV/0!" = "#DIV/0!", "#VALUE!" = "#WERT!", "#REF!" = "#BEZUG!",
         "#NAME?" = "#NAME?", "#NUM!" = "#ZAHL!", "#N/A" = "#NV"),
  es = c("#NULL!" = "#\u00a1NULO!", "#DIV/0!" = "#\u00a1DIV/0!", "#VALUE!" = "#\u00a1VALOR!", "#REF!" = "#\u00a1REF!",
         "#NAME?" = "#\u00bfNOMBRE?", "#NUM!" = "#\u00a1NUM!", "#N/A" = "#N/A"),
  fr = c("#NULL!" = "#NUL!", "#DIV/0!" = "#DIV/0!", "#VALUE!" = "#VALEUR!", "#REF!" = "#REF!",
         "#NAME?" = "#NOM?", "#NUM!" = "#NOMBRE!", "#N/A" = "#N/A"),
  it = c("#NULL!" = "#NULLO!", "#DIV/0!" = "#DIV/0!", "#VALUE!" = "#VALORE!", "#REF!" = "#RIF!",
         "#NAME?" = "#NOME?", "#NUM!" = "#NUM!", "#N/A" = "#N/D"),
  nl = c("#NULL!" = "#LEEG!", "#DIV/0!" = "#DEEL/0!", "#VALUE!" = "#WAARDE!", "#REF!" = "#VERW!",
         "#NAME?" = "#NAAM?", "#NUM!" = "#GETAL!", "#N/A" = "#N/B")
)

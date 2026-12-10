# Function catalog

calcforge implements 166 Excel-compatible functions. Signatures
below use Excel conventions: `name(required, [optional], ...)`
where `...` accepts further arguments of the same kind. Unknown
function names evaluate to `#NAME?`. Custom functions are covered
in [api.md](api.md) section 5. Array-returning functions are
specified in [dynamic-arrays.md](dynamic-arrays.md) section 5.

Functions marked "(volatile)" re-evaluate on every recalculation
pass, together with their dependents; the policy is specified in
[formula-language.md](formula-language.md) section 4.1.

Coverage statement: the catalog covers the math, statistical,
logical, text, lookup, date/time, information, and dynamic-array
families listed below. Functions outside the catalog (financial,
engineering, cube, web, and database families) evaluate to
`#NAME?`.

## Math

| Function                            | Description                                   |
| ----------------------------------- | --------------------------------------------- |
| `ABS(number)`                       | Absolute value                                |
| `CEILING(number, [significance])`   | Round away from zero to a multiple            |
| `COS(number)`                       | Cosine                                        |
| `EVEN(number)`                      | Round away from zero to the next even integer |
| `EXP(number)`                       | e raised to a power                           |
| `FACT(number)`                      | Factorial                                     |
| `FLOOR(number, [significance])`     | Round toward zero to a multiple               |
| `GCD(number, ...)`                  | Greatest common divisor                       |
| `INT(number)`                       | Round down to an integer                      |
| `LCM(number, ...)`                  | Least common multiple                         |
| `LN(number)`                        | Natural logarithm                             |
| `LOG(number, [base])`               | Logarithm                                     |
| `LOG10(number)`                     | Base-10 logarithm                             |
| `MOD(number, divisor)`              | Remainder                                     |
| `MROUND(number, multiple)`          | Round to the nearest multiple                 |
| `ODD(number)`                       | Round away from zero to the next odd integer  |
| `PI()`                              | The constant pi                               |
| `POWER(number, power)`              | Number raised to a power                      |
| `PRODUCT(number, ...)`              | Product of arguments                          |
| `QUOTIENT(numerator, denominator)`  | Integer part of a quotient                    |
| `RAND()`                            | Random number in [0, 1) (volatile)            |
| `RANDBETWEEN(bottom, top)`          | Random integer in a range (volatile)          |
| `ROUND(number, num_digits)`         | Round half away from zero                     |
| `ROUNDDOWN(number, num_digits)`     | Round toward zero                             |
| `ROUNDUP(number, num_digits)`       | Round away from zero                          |
| `SIGN(number)`                      | Sign: -1, 0, or 1                             |
| `SIN(number)`                       | Sine                                          |
| `SQRT(number)`                      | Square root                                   |
| `SUM(number, ...)`                  | Sum of arguments                              |
| `SUMPRODUCT(array1, [array2], ...)` | Sum of element-wise products                  |
| `SUMSQ(number, ...)`                | Sum of squares                                |
| `TAN(number)`                       | Tangent                                       |
| `TRUNC(number, [num_digits])`       | Truncate toward zero                          |

## Statistical

| Function                                                   | Description                              |
| ---------------------------------------------------------- | ---------------------------------------- |
| `AVERAGE(number, ...)`                                     | Arithmetic mean                          |
| `AVERAGEIF(range, criteria, [average_range])`              | Mean of cells meeting a criterion        |
| `AVERAGEIFS(average_range, criteria_range, criteria, ...)` | Mean of cells meeting all criteria       |
| `COUNT(value, ...)`                                        | Count of numeric values                  |
| `COUNTA(value, ...)`                                       | Count of non-empty values                |
| `COUNTBLANK(range)`                                        | Count of empty cells                     |
| `COUNTIF(range, criteria)`                                 | Count of cells meeting a criterion       |
| `COUNTIFS(criteria_range, criteria, ...)`                  | Count of cells meeting all criteria      |
| `LARGE(array, k)`                                          | k-th largest value                       |
| `MAX(number, ...)`                                         | Maximum                                  |
| `MAXIFS(max_range, criteria_range, criteria, ...)`         | Maximum of cells meeting all criteria    |
| `MEDIAN(number, ...)`                                      | Median                                   |
| `MIN(number, ...)`                                         | Minimum                                  |
| `MINIFS(min_range, criteria_range, criteria, ...)`         | Minimum of cells meeting all criteria    |
| `MODE(number, ...)`                                        | Most frequent value                      |
| `PERCENTILE.INC(array, k)`                                 | k-th percentile, inclusive               |
| `RANK.EQ(number, ref, [order])`                            | Rank of a value in a list                |
| `SMALL(array, k)`                                          | k-th smallest value                      |
| `STDEV.P(number, ...)`                                     | Population standard deviation            |
| `STDEV.S(number, ...)`                                     | Sample standard deviation                |
| `SUBTOTAL(function_num, ref, ...)`                         | Aggregate with nested-SUBTOTAL exclusion |
| `SUMIF(range, criteria, [sum_range])`                      | Sum of cells meeting a criterion         |
| `SUMIFS(sum_range, criteria_range, criteria, ...)`         | Sum of cells meeting all criteria        |
| `VAR.P(number, ...)`                                       | Population variance                      |
| `VAR.S(number, ...)`                                       | Sample variance                          |

Criteria strings follow Excel rules: comparison prefixes (`>=5`,
`<>x`), wildcards (`*`, `?`, `~` escape) for text equality, and
date/number coercion of the criterion.

## Logical

| Function                                              | Description                                   |
| ----------------------------------------------------- | --------------------------------------------- |
| `AND(logical, ...)`                                   | TRUE when all arguments are TRUE              |
| `CHOOSE(index_num, value1, ...)`                      | Value at a 1-based index                      |
| `FALSE()`                                             | The boolean FALSE                             |
| `IF(logical_test, value_if_true, [value_if_false])`   | Conditional value                             |
| `IFERROR(value, value_if_error)`                      | Value, or fallback on error                   |
| `IFNA(value, value_if_na)`                            | Value, or fallback on `#N/A`                  |
| `IFS(test1, value1, ...)`                             | First value whose test is TRUE                |
| `NA()`                                                | The `#N/A` error                              |
| `NOT(logical)`                                        | Logical negation                              |
| `OR(logical, ...)`                                    | TRUE when any argument is TRUE                |
| `SWITCH(expression, value1, result1, ..., [default])` | Match against cases                           |
| `TRUE()`                                              | The boolean TRUE                              |
| `XOR(logical, ...)`                                   | TRUE when an odd number of arguments are TRUE |

## Text

| Function                                                                                    | Description                                                                       |
| ------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------- |
| `CHAR(number)`                                                                              | Character for a code point (1-255 range semantics)                                |
| `CLEAN(text)`                                                                               | Remove non-printable characters                                                   |
| `CODE(text)`                                                                                | Code point of the first character                                                 |
| `CONCAT(text, ...)`                                                                         | Concatenate values and ranges                                                     |
| `CONCATENATE(text, ...)`                                                                    | Concatenate values                                                                |
| `DOLLAR(number, [decimals])`                                                                | Currency-format text                                                              |
| `EXACT(text1, text2)`                                                                       | Case-sensitive equality                                                           |
| `FIND(find_text, within_text, [start_num])`                                                 | Case-sensitive search position                                                    |
| `FIXED(number, [decimals], [no_commas])`                                                    | Fixed-decimal text                                                                |
| `LEFT(text, [num_chars])`                                                                   | Leading characters                                                                |
| `LEN(text)`                                                                                 | Character count                                                                   |
| `LOWER(text)`                                                                               | Lowercase                                                                         |
| `MID(text, start_num, num_chars)`                                                           | Substring                                                                         |
| `PROPER(text)`                                                                              | Title case                                                                        |
| `REPLACE(old_text, start_num, num_chars, new_text)`                                         | Replace a substring                                                               |
| `REPT(text, number_times)`                                                                  | Repeat text                                                                       |
| `RIGHT(text, [num_chars])`                                                                  | Trailing characters                                                               |
| `SEARCH(find_text, within_text, [start_num])`                                               | Case-insensitive search with wildcards                                            |
| `SUBSTITUTE(text, old_text, new_text, [instance_num])`                                      | Replace occurrences                                                               |
| `T(value)`                                                                                  | Text value, or empty for non-text                                                 |
| `TEXT(value, format_text)`                                                                  | Format a number or date as text                                                   |
| `TEXTAFTER(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])`     | Text after a delimiter occurrence; negative `instance_num` counts from the end    |
| `TEXTBEFORE(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])`    | Text before a delimiter occurrence; negative `instance_num` counts from the end   |
| `TEXTJOIN(delimiter, ignore_empty, text, ...)`                                              | Join with a delimiter                                                             |
| `TEXTSPLIT(text, col_delimiter, [row_delimiter], [ignore_empty], [match_mode], [pad_with])` | Split text into a spilled array; ragged rows pad with `pad_with` (default `#N/A`) |
| `TRIM(text)`                                                                                | Collapse whitespace                                                               |
| `UNICHAR(number)`                                                                           | Character for a Unicode code point                                                |
| `UNICODE(text)`                                                                             | Code point of the first character                                                 |
| `UPPER(text)`                                                                               | Uppercase                                                                         |
| `VALUE(text)`                                                                               | Number from text                                                                  |

TEXT supports the common Excel format codes: numeric placeholders
(`0`, `#`, `?`), grouping and decimals, percent, fractions of the
form `?/?`, date and time codes (`yyyy`, `mm`, `dd`, `hh`, `ss`,
month and weekday names), and quoted literals.

## Lookup and reference

| Function                                                                                         | Description                                                                                                        |
| ------------------------------------------------------------------------------------------------ | ------------------------------------------------------------------------------------------------------------------ |
| `COLUMN([reference])`                                                                            | Column number of a reference                                                                                       |
| `COLUMNS(array)`                                                                                 | Column count                                                                                                       |
| `HLOOKUP(lookup_value, table_array, row_index_num, [range_lookup])`                              | Horizontal lookup                                                                                                  |
| `INDEX(array, row_num, [column_num], [area_num])`                                                | Element, row, or column; `area_num` selects a union area                                                           |
| `INDIRECT(ref_text, [a1])`                                                                       | Reference named by text (volatile)                                                                                 |
| `LOOKUP(lookup_value, lookup_vector, [result_vector])`                                           | Vector lookup                                                                                                      |
| `MATCH(lookup_value, lookup_array, [match_type])`                                                | Position of a match                                                                                                |
| `OFFSET(reference, rows, cols, [height], [width])`                                               | Shifted reference (volatile)                                                                                       |
| `ROW([reference])`                                                                               | Row number of a reference                                                                                          |
| `ROWS(array)`                                                                                    | Row count                                                                                                          |
| `VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])`                              | Vertical lookup                                                                                                    |
| `XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])` | Exact, approximate, or wildcard lookup; `match_mode` 0/-1/1/2, `search_mode` 1/-1/2/-2; multi-column returns spill |
| `XMATCH(lookup_value, lookup_array, [match_mode], [search_mode])`                                | 1-based position of a match; same modes as `XLOOKUP`                                                               |

## Date and time

Dates are Excel 1900 serials; see
[formula-language.md](formula-language.md) section 6.

| Function                                        | Description                                       |
| ----------------------------------------------- | ------------------------------------------------- |
| `DATE(year, month, day)`                        | Serial for a date                                 |
| `DATEDIF(start_date, end_date, unit)`           | Interval in units `Y`, `M`, `D`, `YM`, `MD`, `YD` |
| `DATEVALUE(date_text)`                          | Serial from date text                             |
| `DAY(serial_number)`                            | Day of month                                      |
| `DAYS(end_date, start_date)`                    | Days between dates                                |
| `EDATE(start_date, months)`                     | Date shifted by months                            |
| `EOMONTH(start_date, months)`                   | End of month                                      |
| `HOUR(serial_number)`                           | Hour of day                                       |
| `MINUTE(serial_number)`                         | Minute of hour                                    |
| `MONTH(serial_number)`                          | Month of year                                     |
| `NETWORKDAYS(start_date, end_date, [holidays])` | Working days in a range                           |
| `NOW()`                                         | Current date and time serial (volatile)           |
| `SECOND(serial_number)`                         | Second of minute                                  |
| `TIME(hour, minute, second)`                    | Time fraction                                     |
| `TIMEVALUE(time_text)`                          | Time fraction from text                           |
| `TODAY()`                                       | Current date serial (volatile)                    |
| `WEEKDAY(serial_number, [return_type])`         | Day of week                                       |
| `WEEKNUM(serial_number, [return_type])`         | Week number (system 1 and 2)                      |
| `WORKDAY(start_date, days, [holidays])`         | Date shifted by working days                      |
| `YEAR(serial_number)`                           | Year                                              |

## Information

| Function                | Description                                                |
| ----------------------- | ---------------------------------------------------------- |
| `ERROR.TYPE(error_val)` | Numeric code of an error                                   |
| `ISBLANK(value)`        | TRUE for empty cells                                       |
| `ISERR(value)`          | TRUE for errors except `#N/A`                              |
| `ISERROR(value)`        | TRUE for any error                                         |
| `ISLOGICAL(value)`      | TRUE for booleans                                          |
| `ISNA(value)`           | TRUE for `#N/A`                                            |
| `ISNONTEXT(value)`      | TRUE for non-text values                                   |
| `ISNUMBER(value)`       | TRUE for numbers                                           |
| `ISREF(value)`          | TRUE for references                                        |
| `ISTEXT(value)`         | TRUE for text                                              |
| `N(value)`              | Numeric form of a value                                    |
| `TYPE(value)`           | Type code: 1 number, 2 text, 4 boolean, 16 error, 64 array |

## Dynamic arrays

FILTER, SORT, SORTBY, UNIQUE, SEQUENCE, RANDARRAY, TAKE, DROP,
HSTACK, VSTACK, and TRANSPOSE are specified in
[dynamic-arrays.md](dynamic-arrays.md) section 5.

## LET, LAMBDA, and higher-order functions

LET, LAMBDA, ISOMITTED, MAP, REDUCE, SCAN, BYROW, BYCOL, and
MAKEARRAY are specified in [lambda.md](lambda.md).

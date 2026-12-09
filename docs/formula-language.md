# Formula language

This document specifies the formula language: lexical forms,
references, operators and precedence, and the coercion rules that
govern evaluation. The language follows Excel semantics. Examples
are executed in [examples/basic.ts](../examples/basic.ts),
[examples/dates.ts](../examples/dates.ts), and
[examples/errors-and-cycles.ts](../examples/errors-and-cycles.ts).

## 1. Lexical forms

A formula is an expression. The leading `=` is optional in
`setFormula` input and is not part of the expression.

| Form           | Syntax                   | Notes                                     |
| -------------- | ------------------------ | ----------------------------------------- |
| Number         | `12`, `3.5`, `1e3`, `.5` | IEEE 754 double                           |
| String         | `"text"`                 | `""` inside a string is a literal quote   |
| Boolean        | `TRUE`, `FALSE`          | Case-insensitive                          |
| Error literal  | `#DIV/0!`, `#N/A`, ...   | Evaluates to the error value              |
| Array constant | `{1,2;3,4}`              | `,` separates columns, `;` separates rows |
| Name           | `TaxRate`                | Defined name or function name             |

Whitespace is insignificant outside string literals and quoted
sheet names.

## 2. References

### 2.1 A1 references

| Form                 | Meaning                                                                              |
| -------------------- | ------------------------------------------------------------------------------------ |
| `A1`                 | Relative cell reference                                                              |
| `$A$1`, `A$1`, `$A1` | Absolute column and/or row                                                           |
| `A1:B2`              | Rectangular range                                                                    |
| `A:B`                | Whole columns A through B                                                            |
| `1:3`                | Whole rows 1 through 3                                                               |
| `Sheet2!A1`          | Cell on another sheet                                                                |
| `'My Sheet'!A1`      | Quoted sheet name (required with spaces or punctuation)                              |
| `A1#`                | Spill range of the array anchored at A1 (see [dynamic-arrays.md](dynamic-arrays.md)) |

A reference to a sheet that does not exist evaluates to `#REF!`.
Whole-column and whole-row ranges span the full sheet bounds
(1,048,576 rows, 16,384 columns); evaluation reads only stored
cells, so whole-column aggregates are proportional to stored cells,
not to the sheet size.

### 2.2 R1C1 references

`R1C1`, `R[-1]C[2]`, `R1C`, `RC1`, and `RC` are accepted and
converted to A1 coordinates relative to the formula cell at parse
time.

### 2.3 3D references

`Sheet1:Sheet3!A1` denotes cell A1 on every sheet from Sheet1 to
Sheet3 in workbook sheet order. The rectangle may be a single cell,
a range, a whole column (`Sheet1:Sheet3!A:A`), or a whole row
(`Sheet1:Sheet3!1:1`). Endpoints may be written in either order. A
missing endpoint evaluates to `#REF!`. Evaluation stacks the
per-sheet rectangles sheet-major into one array; aggregates such as
SUM and AVERAGE operate over the stack. Quoted spans are written as
one quoted string: `'Jan:Mar'!A1`.

```ts
sheet.setFormula("A1", "=SUM(Jan:Mar!B2)"); // B2 on Jan, Feb, Mar
```

### 2.4 Structured references

`Sales[Qty]`, `Sales[[#All],[Qty]]`, and `Sales[@Qty]` reference
Excel Table regions. Structured references are specified in
[tables.md](tables.md).

### 2.5 Reference operators

The range operator `:` forms a rectangle between two references.
The intersection (space) and union (`,`) reference operators are
not supported; formulas using them evaluate to `#NAME?`.

## 3. Operators and precedence

Operators bind from tightest to loosest:

| Precedence | Operators                       | Notes                                        |
| ---------- | ------------------------------- | -------------------------------------------- |
| 1          | references, `#` spill range     |                                              |
| 2          | unary `-`, unary `+`            | Binds tighter than `^`: `-2^2` is 4          |
| 3          | `%` (postfix percent)           | `50%` is 0.5                                 |
| 4          | `^`                             | Left-associative, as in Excel: `2^3^2` is 64 |
| 5          | `*`, `/`                        |                                              |
| 6          | `+`, `-`                        |                                              |
| 7          | `&`                             | Concatenation                                |
| 8          | `=`, `<>`, `<`, `<=`, `>`, `>=` | Comparison                                   |

## 4. Evaluation

Evaluation is by value. A formula cell holds one `CellValue`
([api.md](api.md) section 1). Array results spill into adjacent
cells; array semantics are specified in
[dynamic-arrays.md](dynamic-arrays.md).

Errors propagate: an operator or function that receives an error
operand returns that error, except for functions defined to inspect
errors (IFERROR, IFNA, ISERROR, ISERR, ISNA, ERROR.TYPE, TYPE, N,
and the IF family when the error is in an untaken branch).

Division by zero yields `#DIV/0!`. `0^negative` yields `#DIV/0!`.
Operations producing NaN or infinity yield `#NUM!`. A formula that
fails to parse yields `#NAME?`. An unknown function name yields
`#NAME?`. A circular reference yields `#CYCLE!` in every cell of
the cycle.

## 5. Coercion

Coercion applies when an operator or function requires a value of a
specific kind. Error values pass through every coercion unchanged.

### 5.1 To number

| Input   | Result                                                                  |
| ------- | ----------------------------------------------------------------------- |
| number  | the number                                                              |
| empty   | 0                                                                       |
| boolean | 1 for TRUE, 0 for FALSE                                                 |
| string  | parsed number; date/time text parses to its serial; otherwise `#VALUE!` |
| error   | the error                                                               |

### 5.2 To text

| Input   | Result                                                                                |
| ------- | ------------------------------------------------------------------------------------- |
| string  | the string                                                                            |
| number  | general-format text (11 significant digits; scientific notation outside [1e-4, 1e11)) |
| boolean | `TRUE` or `FALSE`                                                                     |
| empty   | `""`                                                                                  |
| error   | the error                                                                             |

### 5.3 To boolean

| Input   | Result                                                                                          |
| ------- | ----------------------------------------------------------------------------------------------- |
| boolean | the boolean                                                                                     |
| number  | FALSE for 0, TRUE otherwise                                                                     |
| empty   | FALSE                                                                                           |
| string  | `TRUE`/`FALSE` (trimmed, case-insensitive); numeric text coerces by number; otherwise `#VALUE!` |
| error   | the error                                                                                       |

### 5.4 Comparison

Comparisons do not coerce across kinds. Values order by kind rank:
number < string < boolean. Within a kind, numbers compare
numerically, strings compare case-insensitively, and FALSE < TRUE.
An empty operand adopts the other operand's kind (0, `""`, or
FALSE). Consequently `1="1"` is FALSE and `TRUE>999999` is TRUE.

### 5.5 Aggregate coercion

Aggregate functions (SUM, AVERAGE, COUNT, and relatives) ignore
text and boolean values inside ranges, and propagate errors found
in ranges. Scalar arguments coerce by sections 5.1-5.3, so
`SUM("3", TRUE)` is 4 while `SUM(A1:A2)` over text cells is 0.

## 6. Dates and times

Dates are serial numbers in the Excel 1900 system, including the
fictitious 1900-02-29 (serial 60). Serial 1 is 1900-01-01. Times
are fractional parts of a day. Date and time functions are listed
in [functions.md](functions.md). A cell displays as a date when its
number format is a date format; the stored value is always the
serial number. See [examples/dates.ts](../examples/dates.ts).

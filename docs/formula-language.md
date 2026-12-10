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
sheet names, except between two reference operands, where it is
the intersection operator (section 2.5).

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

Three operators combine references. They bind tighter than every
other operator (section 3).

| Operator     | Syntax          | Meaning                                                          |
| ------------ | --------------- | ---------------------------------------------------------------- |
| Range        | `A1:B2`         | The rectangle between two references                             |
| Intersection | `A1:B5 B3:D4`   | The overlapping rectangle of two references                      |
| Union        | `(A1:A3,C1:C3)` | The areas of two or more references, as one multi-area reference |

The intersection operator is whitespace between two reference
operands. Its result is the overlap of the two rectangles; an
empty overlap evaluates to `#NULL!`. Intersection distributes over
union operands: `(A1:A3,B1:B3) A2:B2` intersects each union area
with `A2:B2` and unions the overlaps. Intersection operands may be
any reference form, including structured references, spill ranges,
and calls to INDIRECT, OFFSET, or INDEX.

The union operator is a comma inside parentheses. Parentheses
disambiguate union commas from argument commas: in
`SUM((A1:A3,C1:C3))` the inner commas form one union argument,
while `SUM(A1:A3,C1:C3)` passes two arguments. Union operands
must be references; a non-reference operand is a parse error.
Nested unions flatten. The `~` operator is accepted as a union
alias for compatibility with LibreOffice-written files.

A union evaluates to its areas stacked vertically into one array;
areas narrower than the widest area are padded with empty cells.
Aggregates operate over the stack. A union used where a single
scalar is required (arithmetic, comparison, concatenation, unary
operators, scalar function arguments) evaluates to `#VALUE!`.
INDEX selects one area of a union with its fourth argument,
`area_num` (section 2.7).

```ts
sheet.setFormula("E1", "=SUM(A1:B3 B2:B3)"); // overlap only
sheet.setFormula("E2", "=SUM((A1:A3,C1:C3))"); // both areas
sheet.setFormula("E3", "=INDEX((A1:A3,C1:C3),2,1,2)"); // C2
```

### 2.6 INDIRECT and OFFSET

INDIRECT and OFFSET produce references at evaluation time. Both
are volatile (section 4.1).

`INDIRECT(ref_text, a1?)` parses `ref_text` as a reference and
evaluates it. The text may be an A1 reference, a range, a
sheet-qualified reference, a defined name, a table name (its data
body), or a reference-operator expression. With `a1` FALSE the
text must use R1C1 notation (section 2.2); A1 text in R1C1 mode
is invalid. Text that does not denote a reference evaluates to
`#REF!`.

`OFFSET(reference, rows, cols, height?, width?)` returns the
reference shifted by `rows` and `cols` from the top-left corner
of `reference`, resized to `height` by `width` (default: the size
of `reference`). The result is a reference: it spills in array
context and feeds aggregates as a range. A result that leaves the
sheet bounds, or a non-positive height or width, evaluates to
`#REF!`.

`INDEX(reference, row_num, column_num?, area_num?)` returns the
cell, row, or column at the given position. A zero row or column
number selects a whole column or row. For a multi-area reference,
`area_num` selects the area first; omitting `area_num` for a
multi-area reference evaluates to `#VALUE!`, and an out-of-range
area evaluates to `#REF!`.

### 2.7 Reference dependency rules

Every reference in a formula is a precedent of the formula cell,
including references formed by the operators of section 2.5. The
target resolved by INDIRECT, and the rectangle computed by
OFFSET, become precedents after each evaluation and replace the
precedents of the previous evaluation: editing the resolved
target dirties the cell, and editing a target the text no longer
names does not. A cycle through INDIRECT evaluates to `#CYCLE!`,
as with static references.

## 3. Operators and precedence

Operators bind from tightest to loosest:

| Precedence | Operators                       | Notes                                        |
| ---------- | ------------------------------- | -------------------------------------------- |
| 1          | references, `#` spill range     |                                              |
| 2          | intersection, union             | Section 2.5                                  |
| 3          | unary `-`, unary `+`            | Binds tighter than `^`: `-2^2` is 4          |
| 4          | `%` (postfix percent)           | `50%` is 0.5                                 |
| 5          | `^`                             | Left-associative, as in Excel: `2^3^2` is 64 |
| 6          | `*`, `/`                        |                                              |
| 7          | `+`, `-`                        |                                              |
| 8          | `&`                             | Concatenation                                |
| 9          | `=`, `<>`, `<`, `<=`, `>`, `>=` | Comparison                                   |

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
the cycle. Circularity is determined from precedents, as in
Excel: a cycle through an untaken `IF` branch is still a cycle,
and a cycle through `INDIRECT` or through a spill's own
rectangle is a cycle once evaluation traverses it. Cells
downstream of a cycle read `#CYCLE!` as an ordinary error value.

Resource limits bound hostile inputs. A range read materializes
at most 8,388,608 cells; a read beyond the cap yields `#VALUE!`.
Text values are capped at 32,767 characters; an operation
producing longer text yields `#VALUE!`. Formula nesting is
capped at 256 levels of syntactic nesting and 1,024 levels of
expression depth; a formula beyond the cap fails to parse.

### 4.3 Name resolution

A name in a formula resolves in this order:

1. A `LET` binding or `LAMBDA` parameter in scope at that point
   (innermost binding first). Local bindings shadow everything
   below.
2. For a call `NAME(args)`: a registry function of that name,
   then a defined name holding a lambda, then a cell reference
   holding a lambda. A defined-name lambda cannot shadow a
   built-in function name.
3. For a value read: a defined name, then a table name, then a
   cell reference of that shape.

`LET` and `LAMBDA` themselves are specified in
[lambda.md](lambda.md). A `LET` binding holds the evaluated
value of its binding expression, not a reference to it; a
binding whose value is a range can still be consumed by
reference functions (`INDEX`, `OFFSET`, `SUM`) as that range.

### 4.2 Empty-cell materialization

An empty cell holds the empty value. Reading a range preserves
emptiness: aggregates ignore empty elements, and blank-counting
functions (COUNTBLANK, COUNTA) observe them. A single-cell
reference dereferenced to a scalar follows the coercion rules of
section 5: arithmetic treats it as 0, concatenation as `""`, and
comparison adopts the other operand's kind, so `A1=0`, `A1=""`,
and `A1=FALSE` are all TRUE when A1 is empty.

Materialization applies where a value is stored:

1. A formula whose scalar result is the empty value stores the
   number 0. `=A1` over an empty A1 therefore holds 0, and
   downstream references observe 0 (COUNT over the result cell
   counts it; ISBLANK over it is FALSE).
2. A spilled array stores 0 in positions whose source element is
   empty. `=A1:A3` spilled over a blank A2 shows 0 in the middle
   cell.
3. The referenced empty cell itself remains empty: `getValue`
   reports the empty value for it, ISBLANK over it is TRUE, and
   ISNUMBER over it is FALSE.
4. An empty string result (`=""`) is text, not empty; it never
   materializes to 0.

INDEX and INDIRECT results follow the same rule: a scalar result
that resolves to an empty cell stores 0.

### 4.1 Volatile functions and recalculation

A volatile function returns a value that can change without any
cell changing: NOW, TODAY, RAND, RANDBETWEEN, RANDARRAY, INDIRECT,
and OFFSET. Custom functions declare volatility in their registry
definition ([api.md](api.md)).

The recalculation policy is:

1. A cell whose formula contains a volatile function is
   volatile-affected. A cell that depends on a volatile-affected
   cell, directly or transitively, is also volatile-affected.
2. When volatile recalculation is enabled (the default), every
   volatile-affected cell is dirty after any workbook change and
   at the start of every `recalculate()` pass. Reading a dirty
   cell evaluates it.
3. Cells that are not volatile-affected keep incremental
   behavior: they re-evaluate only when a precedent changes.
4. With `volatileRecalc: false`, rule 2 does not apply. Volatile
   cells then re-evaluate only when a precedent changes, like any
   other cell. The INDIRECT and OFFSET dependency rules of
   section 2.7 apply in both modes.

NOW and TODAY read the workbook clock, and the RAND family reads
the workbook random source. Both are injectable through
`WorkbookOptions` ([api.md](api.md)); the defaults are the system
clock and `Math.random`. See
[examples/volatile.ts](../examples/volatile.ts).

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

### 5.6 Criteria matching

The COUNTIF/SUMIF family (COUNTIF, COUNTIFS, SUMIF, SUMIFS,
AVERAGEIF, AVERAGEIFS, MAXIFS, MINIFS) matches cells against
criteria with Excel's criteria semantics, which differ from cell
comparison:

1. A criteria is an optional operator (`=`, `<>`, `<`, `<=`, `>`,
   `>=`) followed by an operand. A bare operand means `=`.
2. Equality is type-aware. A numeric criteria value matches
   number cells. A text operand that parses as a number or a
   date also matches numeric text cells. A `TRUE` or `FALSE`
   text operand matches boolean cells and matching text cells.
   A criteria given by an empty cell acts as the numeric
   criteria 0. Text equality is case-insensitive.
3. Empty cells match only the empty criteria (`=` or `""`).
   `<>` matches every non-empty cell, error cells included;
   `<>x` matches every cell not equal to x, error cells
   included.
4. Relational criteria with a numeric operand compare number
   cells and numeric text cells; an empty cell compares as 0.
   Boolean and non-numeric text cells never match. A boolean
   operand compares boolean cells only; a text operand compares
   text cells, with empty as `""`.
5. Wildcards (`*`, `?`, with `~` escaping `*`, `?`, `~`) apply
   to equality criteria. A pattern with a literal character also
   matches number cells by their general-format text (`1*`
   matches 123); a pattern of wildcards only matches text cells.
6. All criteria ranges in one call must have equal dimensions;
   otherwise the result is `#VALUE!`. The IFS sum ranges must
   match the criteria dimensions exactly. SUMIF and AVERAGEIF
   resize their sum range to the criteria shape from its
   top-left cell.
7. Array criteria broadcast: `COUNTIF(range, {">1",">2"})`
   spills one result per criterion.

MAXIFS and MINIFS return 0 when nothing matches; AVERAGEIFS
returns `#DIV/0!`. An error in a summed or averaged cell at a
matching position propagates.

## 6. Dates and times

Dates are serial numbers in the Excel 1900 system, including the
fictitious 1900-02-29 (serial 60). Serial 1 is 1900-01-01. Times
are fractional parts of a day. Date and time functions are listed
in [functions.md](functions.md). A cell displays as a date when its
number format is a date format; the stored value is always the
serial number. See [examples/dates.ts](../examples/dates.ts).

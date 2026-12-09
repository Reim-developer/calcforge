# calcforge API reference

## 1. Value model

Every cell evaluates to exactly one `CellValue`:

```ts
type CellValue =
  | { readonly kind: "empty" }
  | { readonly kind: "number"; readonly value: number }
  | { readonly kind: "string"; readonly value: string }
  | { readonly kind: "boolean"; readonly value: boolean }
  | { readonly kind: "error"; readonly code: ErrorCode };
```

`ErrorCode` is one of `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`,
`#N/A`, `#NULL!`, `#CYCLE!`, `#SPILL!`, `#CALC!`. Errors are values. The
public API does not throw for formula errors; it throws only for
programmer errors such as an invalid cell address passed to
`cellAddress`.

Cell input accepted by `setCell` is `CellInput`:
`number | string | boolean | null | CellValue`. A string input is a text
cell, not a formula; use `setFormula` for formulas.

## 2. Workbook

```ts
class Workbook {
  constructor(options?: WorkbookOptions);
  addSheet(name: string): Sheet;
  sheet(name: string): Sheet; // creates the sheet if absent
  sheetNames(): string[];
  hasSheet(sheet: string): boolean;
  setCell(sheet: string, address: CellAddress | string, value: CellInput): void;
  setFormula(sheet: string, address: CellAddress | string, formula: string): void;
  getValue(sheet: string, address: CellAddress | string): CellValue;
  getFormula(sheet: string, address: CellAddress | string): string | undefined;
  recalculate(): void;
  evaluateFormula(formula: string, sheet?: string, origin?: CellCoord): CellValue;
  defineName(name: string, value: CellInput | EvalValue): void;
  formulaCells(): { sheet: string; address: string; formula: string; value: CellValue }[];
  readonly functions: FunctionRegistry;
}
```

`WorkbookOptions`:

| Option           | Type               | Default          | Meaning                                                                                                |
| ---------------- | ------------------ | ---------------- | ------------------------------------------------------------------------------------------------------ |
| `volatileRecalc` | `boolean`          | `true`           | Volatile functions (NOW, TODAY, RAND, RANDBETWEEN, RANDARRAY) re-evaluate on every recalculation pass. |
| `now`            | `() => Date`       | system clock     | Clock source for TODAY and NOW.                                                                        |
| `random`         | `() => number`     | `Math.random`    | Random source in [0, 1) for RAND, RANDBETWEEN, and RANDARRAY.                                          |
| `functions`      | `FunctionRegistry` | default registry | Function set for this workbook.                                                                        |

Recalculation semantics: changing a cell marks its transitive dependents
dirty, including formulas whose ranges contain the changed cell. Dirty
cells re-evaluate on next read; `recalculate()` evaluates all dirty and
volatile cells eagerly. A dependency cycle evaluates to `#CYCLE!` for
every cell in the cycle.

A formula whose result is an array spills into the adjacent cells
(Section 5). Dependents of a spilled cell depend on the spill anchor:
changing an input re-evaluates the anchor and every dependent of its
spill range. Writing a value or formula into a spilled cell obstructs
the spill (the anchor evaluates to `#SPILL!`); clearing the cell with
`setCell(address, null)` restores the spill. `evaluateFormula` returns a
scalar: an array result reduces to its top-left element.

`WorkbookBuilder` tracks sheet names at the type level:

```ts
const wb = new WorkbookBuilder().addSheet("Data").addSheet("Report").build();
wb.sheet("Data"); // typed
```

## 3. Sheet

```ts
class Sheet {
  readonly name: string;
  setCell(address: CellAddress | string, value: CellInput): this;
  setFormula(address: CellAddress | string, formula: string): this;
  getValue(address: CellAddress | string): CellValue;
  getNumber(address: CellAddress | string): number | undefined;
  getString(address: CellAddress | string): string | undefined;
  getBoolean(address: CellAddress | string): boolean | undefined;
  getFormula(address: CellAddress | string): string | undefined;
}
```

Typed getters return `undefined` when the cell holds another type.

## 4. Addresses

Rows and columns are 1-based. `cellAddress(text)` validates and brands an
A1 address; `coordOf`, `coordToA1`, `colToLetters`, `lettersToCol`,
`parseA1`, and `parseR1C1` convert between forms. Formulas accept A1
references (`$A$1`, `A1`), R1C1 references (`R1C1`, `R[-1]C[2]`, `RC`),
ranges (`A1:B3`), whole-column and whole-row ranges (`A:A`, `1:1`),
spill-range references (`A1#`, Section 5), and sheet-qualified
references (`Data!A1`, `'My Sheet'!A1`).

## 5. Formula language

Operators, from tightest to loosest binding: range (`:`), spill-range
postfix (`#`), unary minus, percent postfix (`%`), exponentiation (`^`,
left-associative), `*` and `/`, `+` and `-`, concatenation (`&`),
comparison (`=`, `<>`, `<`, `<=`, `>`, `>=`). Unary minus binds tighter
than `^`, so `-2^2` is 4. Literals: numbers, strings with `""` escapes,
`TRUE`, `FALSE`, error literals, and array constants (`{1,2;3,4}`).

Semantics follow Excel:

- Comparison ordering: number < text < boolean (`FALSE` < `TRUE`). Text
  comparison is case-insensitive. A number never equals text or a boolean.
  An empty cell compares equal to 0, `""`, and `FALSE` by operand type.
- Arithmetic coerces numeric text and booleans; an empty cell is 0.
  Aggregate functions ignore text, booleans, and empty cells inside
  ranges, and coerce direct scalar arguments.
- `ROUND` rounds half away from zero.
- Dates use the Excel 1900 serial system, including the fictitious
  1900-02-29 at serial 60. Serial 1 is 1900-01-01.
- Criteria (`COUNTIF`, `SUMIF`, and related functions) accept comparison
  prefixes (`>`, `>=`, `<`, `<=`, `=`, `<>`) and wildcards (`*`, `?`,
  with `~` escapes). Numeric criteria match numbers and numeric text
  only.

Unknown functions evaluate to `#NAME?`. Unparseable formulas evaluate to
`#NAME?`.

### Dynamic arrays

A formula whose result is an array larger than 1x1 spills: the formula
cell (the anchor) holds the top-left element, and the remaining elements
occupy the adjacent cells of the spill range.

| Rule          | Behavior                                                                                                                                        |
| ------------- | ----------------------------------------------------------------------------------------------------------------------------------------------- |
| Spill range   | The rectangle anchored at the formula cell with the result's dimensions.                                                                        |
| Spilled cells | Read-only projections of the array result; an empty element reads as 0.                                                                         |
| Obstruction   | A non-empty cell, a formula, or another spill inside the range blocks the spill: the anchor evaluates to `#SPILL!` and no partial spill occurs. |
| Recovery      | Clearing the obstructing cell restores the spill.                                                                                               |
| Resize        | When the result changes size, the spill range grows or shrinks; vacated cells return to empty.                                                  |
| Sheet bounds  | A result that would extend past the last row or column evaluates to `#SPILL!`.                                                                  |
| Spill cycle   | A result that depends on a cell inside its own spill range evaluates to `#CYCLE!` (anchor and spilled cells).                                   |

Array operations broadcast element-wise:

| Operands              | Result shape and padding                              |
| --------------------- | ----------------------------------------------------- |
| Scalar and array      | The scalar repeats at every position.                 |
| Arrays of equal shape | Element-wise over the shared shape.                   |
| Axis of length 1      | That axis repeats.                                    |
| Mismatched extents    | Positions past the shorter extent evaluate to `#N/A`. |

Broadcasting applies to binary operators, to scalar functions whose
arguments are arrays (Section 6), and to `IF`, `IFS`, `IFERROR`,
`IFNA`, `SWITCH`, and `CHOOSE`. In scalar position (for example the
result of `evaluateFormula`), a range reduces by implicit intersection
with the formula cell, or to its top-left element when no intersection
exists.

The spill-range operator refers to a whole spill range: `A1#` is the
spill range of the formula at `A1`, usable anywhere a range is. `A1#`
evaluates to `#REF!` when `A1` does not spill, and to `#SPILL!` when
the spill at `A1` is blocked.

Dynamic-array function semantics:

- `FILTER(array, include, [if_empty])`: `include` is a boolean vector
  with the array's height (row filter) or width (column filter); any
  other shape is `#VALUE!`. No match evaluates to `if_empty`, or to
  `#CALC!` when `if_empty` is omitted.
- `SORT(array, [sort_index], [sort_order], [by_col])`: ascending order
  is numbers, then text (case-insensitive), then `FALSE` < `TRUE`, then
  errors; empty cells sort last in both directions. `sort_index` and
  `sort_order` accept arrays for multi-key sorts. Sorting is stable.
- `SORTBY(array, by_array, [sort_order], ...)`: sorts rows (or columns,
  for horizontal key arrays) by one or more key arrays under the same
  ordering as `SORT`.
- `UNIQUE(array, [by_col], [exactly_once])`: keeps first occurrences in
  order; text compares case-insensitively. An empty result is `#CALC!`.
- `SEQUENCE(rows, [columns], [start], [step])`: row-major arithmetic
  progression. Non-positive dimensions are `#VALUE!`.
- `RANDARRAY([rows], [columns], [min], [max], [integer])`: volatile.
  `min > max` is `#VALUE!`.
- `TAKE(array, rows, [columns])` and `DROP(array, rows, [columns])`:
  negative counts address the far end. A zero `TAKE` count, or a `DROP`
  that removes everything, is `#CALC!`; `TAKE` past the array size caps
  at the array size.
- `HSTACK` and `VSTACK` pad missing positions with `#N/A`.
- `INDEX(array, 0, column)` returns the whole column and
  `INDEX(array, row, 0)` the whole row, as spilling arrays. Array
  row/column indices apply element-wise.

## 6. Function registry

```ts
function defineFunction<
  S extends readonly ArgKind[],
  V extends ArgKind | undefined = undefined,
>(spec: {
  name: string;
  args: S;
  minArgs?: number;
  variadic?: V;
  volatile?: boolean;
  impl: Impl<S, V>;
}): FunctionDef;
```

Argument kinds: `number`, `string`, `boolean`, `value` (scalar
`CellValue`), `range` (`RangeValue`), `any` (`EvalValue`), `numbers`
(all numbers collected from the argument, range-aware). The
implementation signature is derived from the kinds tuple; a mismatched
implementation is a compile error.

When a scalar-kind argument (`number`, `string`, `boolean`, `value`)
evaluates to an array larger than 1x1, the function applies element-wise
with the broadcasting rules of Section 5 and returns an array; an error
element yields that error at its position without invoking the
implementation. `range`, `any`, and `numbers` arguments never lift.

`defineArrayFunction` has the same specification shape; its
implementation returns an `EvalValue` (a `RangeValue` to spill, or a
scalar) and its arguments convert without lifting. `defineLazyFunction`
receives unevaluated argument nodes for conditional and reference
functions and may return an `EvalValue`. `FunctionRegistry` registers
definitions; `defaultRegistry()` returns the built-in set.

## 7. XLSX

```ts
function readXlsx(data: Uint8Array): XlsxWorkbookData;
function workbookFromXlsx(data: Uint8Array, options?: WorkbookOptions): Workbook;
```

`readXlsx` returns sheet names and cells with formulas and cached
values. Array formulas report their covered range as `arrayRef` on the
anchor cell; cells inside the range hold spill results.
`workbookFromXlsx` loads formulas as live cells and does not set
spill-output cells as literals, so array formulas spill on evaluation.
The reader covers workbook structure, shared strings, inline strings,
and cached results; styling and charts are not read. ZIP and inflate
are provided by fflate. Corrupt input throws `ZipError`. XLSX writing
is not supported in this version.

## 8. Function coverage

151 functions. Functions outside this list evaluate to `#NAME?`.

### Math

ABS, CEILING, COS, EVEN, EXP, FACT, FLOOR, GCD, INT, LCM, LN, LOG, LOG10,
MOD, MROUND, ODD, PI, POWER, PRODUCT, QUOTIENT, RAND, RANDBETWEEN,
ROUND, ROUNDDOWN, ROUNDUP, SIGN, SIN, SQRT, SUM, SUMPRODUCT, SUMSQ, TAN,
TRUNC

### Logical

AND, CHOOSE, FALSE, IF, IFERROR, IFNA, IFS, NA, NOT, OR, SWITCH, TRUE, XOR

### Text

CHAR, CLEAN, CODE, CONCAT, CONCATENATE, DOLLAR, EXACT, FIND, FIXED, LEFT,
LEN, LOWER, MID, PROPER, REPLACE, REPT, RIGHT, SEARCH, SUBSTITUTE, T,
TEXT, TEXTJOIN, TRIM, UNICHAR, UNICODE, UPPER, VALUE

`TEXT` supports numeric masks (`0.00`, `#,##0`, `0%`, multi-section
masks) and date masks (`yyyy-mm-dd`, `hh:ss` forms). Full Excel format
code coverage is not claimed.

### Lookup and reference

COLUMN, COLUMNS, HLOOKUP, INDEX, LOOKUP, MATCH, OFFSET, ROW, ROWS,
VLOOKUP, XLOOKUP

`INDIRECT` is not supported. `OFFSET` resolves through the dependency
graph of its base reference and offsets.

### Statistical

AVERAGE, AVERAGEIF, AVERAGEIFS, COUNT, COUNTBLANK, COUNTIF, COUNTIFS,
COUNTA, LARGE, MAX, MAXIFS, MEDIAN, MIN, MINIFS, MODE, PERCENTILE.INC,
RANK.EQ, SMALL, STDEV.P, STDEV.S, SUMIF, SUMIFS, VAR.P, VAR.S

### Date and time

DATE, DATEDIF, DAYS, DATEVALUE, DAY, EDATE, EOMONTH, HOUR, MINUTE,
MONTH, NETWORKDAYS, NOW, SECOND, TIME, TIMEVALUE, TODAY, WEEKDAY,
WEEKNUM, WORKDAY, YEAR

`DATEDIF` unit `MD` follows the Excel definition; Excel's documented
`MD` quirks for end-of-month start dates are reproduced by the anchor
calculation.

### Information

ERROR.TYPE, ISBLANK, ISERR, ISERROR, ISLOGICAL, ISNA, ISNONTEXT,
ISNUMBER, ISREF, ISTEXT, N, TYPE

### Dynamic arrays

DROP, FILTER, HSTACK, RANDARRAY, SEQUENCE, SORT, SORTBY, TAKE,
TRANSPOSE, UNIQUE, VSTACK

Semantics are specified in Section 5.

## 9. Conformance

Function semantics follow ECMA-376 Part 1 and Excel behavior. The test
suite verifies formula results against reference spreadsheet values,
including error paths, coercion edges, date serials around 1900-02-29,
multi-sheet references, and cycles.

## 10. Exclusions in this version

- No `INDIRECT`, no external workbook links, no structured (table)
  references, no 3D references.
- No XLSX writing; no styling, charts, or conditional formatting.
- `TEXT` format codes are a subset (see Section 8).
- `SEQUENCE` and `RANDARRAY` materialize at most 8,388,608 cells;
  larger requests evaluate to `#SPILL!`.

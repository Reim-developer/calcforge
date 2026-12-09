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
`#N/A`, `#NULL!`, `#CYCLE!`. Errors are values. The public API does not
throw for formula errors; it throws only for programmer errors such as an
invalid cell address passed to `cellAddress`.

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

| Option           | Type               | Default          | Meaning                                                                                     |
| ---------------- | ------------------ | ---------------- | ------------------------------------------------------------------------------------------- |
| `volatileRecalc` | `boolean`          | `true`           | Volatile functions (NOW, TODAY, RAND, RANDBETWEEN) re-evaluate on every recalculation pass. |
| `now`            | `() => Date`       | system clock     | Clock source for TODAY and NOW.                                                             |
| `random`         | `() => number`     | `Math.random`    | Random source in [0, 1) for RAND and RANDBETWEEN.                                           |
| `functions`      | `FunctionRegistry` | default registry | Function set for this workbook.                                                             |

Recalculation semantics: changing a cell marks its transitive dependents
dirty, including formulas whose ranges contain the changed cell. Dirty
cells re-evaluate on next read; `recalculate()` evaluates all dirty and
volatile cells eagerly. A dependency cycle evaluates to `#CYCLE!` for
every cell in the cycle.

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
ranges (`A1:B3`), whole-column and whole-row ranges (`A:A`, `1:1`), and
sheet-qualified references (`Data!A1`, `'My Sheet'!A1`).

## 5. Formula language

Operators, from tightest to loosest binding: range (`:`), unary minus,
percent postfix (`%`), exponentiation (`^`, left-associative), `*` and
`/`, `+` and `-`, concatenation (`&`), comparison (`=`, `<>`, `<`, `<=`,
`>`, `>=`). Unary minus binds tighter than `^`, so `-2^2` is 4. Literals:
numbers, strings with `""` escapes, `TRUE`, `FALSE`, error literals, and
array constants (`{1,2;3,4}`). Binary operators broadcast over ranges
element-wise; a range in scalar position reduces by implicit intersection
with the formula cell.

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
implementation is a compile error. `defineLazyFunction` receives
unevaluated argument nodes for conditional and reference functions.
`FunctionRegistry` registers definitions; `defaultRegistry()` returns the
built-in set.

## 7. XLSX

```ts
function readXlsx(data: Uint8Array): XlsxWorkbookData;
function workbookFromXlsx(data: Uint8Array, options?: WorkbookOptions): Workbook;
```

`readXlsx` returns sheet names and cells with formulas and cached
values. `workbookFromXlsx` loads formulas as live cells. The reader
covers workbook structure, shared strings, inline strings, and cached
results; styling and charts are not read. XLSX writing is not supported
in this version.

## 8. Function coverage

140 functions. Functions outside this list evaluate to `#NAME?`.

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

## 9. Conformance

Function semantics follow ECMA-376 Part 1 and Excel behavior. The test
suite verifies formula results against reference spreadsheet values,
including error paths, coercion edges, date serials around 1900-02-29,
multi-sheet references, and cycles.

## 10. Exclusions in this version

- No dynamic-array spilling: a range result in a single cell reduces by
  implicit intersection.
- No `INDIRECT`, no external workbook links, no structured (table)
  references, no 3D references.
- No XLSX writing; no styling, charts, or conditional formatting.
- `TEXT` format codes are a subset (see Section 8).

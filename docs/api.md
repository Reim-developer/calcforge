# calcforge API reference

This document specifies the public API of calcforge: the value model,
the workbook and sheet interfaces, the function registry, and the
error model. Feature-specific reference material is specified in the
feature documents listed in section 7.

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
`#N/A`, `#NULL!`, `#CYCLE!`, `#SPILL!`, `#CALC!`. Errors are values.
The public API does not throw for formula errors; it throws only for
programmer errors such as an invalid cell address passed to
`cellAddress`, an invalid table name passed to `addTable`, or a
malformed ZIP archive passed to `readXlsx` (typed `ZipError`).

Cell input accepted by `setCell` is `CellInput`:
`number | string | boolean | null | CellValue`. A string input is a
text cell, not a formula; use `setFormula` for formulas.

Constructor helpers build values directly: `num(n)`, `str(s)`,
`bool(b)`, `err(code)`, and the constants `EMPTY`, `DIV0`, `NA_ERR`,
`NAME_ERR`, `NUM_ERR`, `NULL_ERR`, `REF_ERR`, `VALUE_ERR`, `CYCLE_ERR`,
`SPILL_ERR`, `CALC_ERR`.

Evaluation also produces `EvalValue`, which extends `CellValue`
with array results (`RangeValue`) and lambda values
(`LambdaValue`). A cell whose formula result is a lambda stores
the lambda: `getValue` reports it as the error value `#CALC!`
(Excel displays `#CALC!` for an uninvoked lambda), while the
lambda remains invocable through the cell reference
([lambda.md](lambda.md) section 4). `isLambda(value)` tests an
`EvalValue` for the lambda kind. `evaluateFormula` likewise
reports a lambda result as `#CALC!`.

## 2. Workbook

```ts
class Workbook {
  constructor(options?: WorkbookOptions);

  addSheet(name: string): Sheet;
  sheet(name: string): Sheet; // creates the sheet when absent
  sheetNames(): string[];
  hasSheet(name: string): boolean;

  setCell(sheet: string, address: CellAddress | string, value: CellInput): void;
  setFormula(sheet: string, address: CellAddress | string, formula: string): void;
  getValue(sheet: string, address: CellAddress | string): CellValue;
  getFormula(sheet: string, address: CellAddress | string): string | undefined;

  setNumberFormat(sheet: string, address: CellAddress | string, format: string | undefined): void;
  getNumberFormat(sheet: string, address: CellAddress | string): string | undefined;

  merge(sheet: string, range: string): void;
  unmerge(sheet: string, range: string): void;
  merges(sheet: string): string[];
  freezePanes(sheet: string, cell: string | undefined): void;
  frozenPanes(sheet: string): string | undefined;
  setColumnWidth(sheet: string, column: string | number, width: number | undefined): void;
  getColumnWidth(sheet: string, column: string | number): number | undefined;
  setRowHeight(sheet: string, row: number, height: number | undefined): void;
  getRowHeight(sheet: string, row: number): number | undefined;

  defineName(name: string, value: CellInput | EvalValue): void;
  defineLambda(name: string, formula: string): void;
  resolveName(name: string): EvalValue | undefined;

  addTable(sheet: string, name: string, ref: string, options?: AddTableOptions): TableInfo;
  getTable(name: string): TableInfo | undefined;
  tables(): TableInfo[];
  appendTableRow(name: string, values: readonly CellInput[]): number;

  recalculate(): void;
  evaluateFormula(sheet: string, formula: string): CellValue;
  snapshot(): WorkbookSnapshot;
}
```

`WorkbookOptions` accepts `now` (clock source for volatile date/time
functions), `random` (random source in [0, 1) for the RAND family),
`volatileRecalc` (volatile recalculation policy, section 4), and
`functions` (a `FunctionRegistry`; defaults to `defaultRegistry()`).

Addresses are A1 strings (`"B3"`) or branded `CellAddress` values
built by `cellAddress(row, col)`, `coordOf`, or `parseA1`. Rows and
columns are 1-based. The sheet bounds are 1,048,576 rows and 16,384
columns.

`setFormula` accepts formula text with or without a leading `=`. A
formula that fails to parse yields `#NAME?` at evaluation; parse
errors do not throw.

`evaluateFormula` evaluates formula text in the context of a sheet
without storing it. The formula cell for relative references is A1.

`defineName` stores a value under a workbook-scope name;
`resolveName` reads it back. `defineLambda(name, formula)`
defines a name holding a lambda from `LAMBDA` formula text (with
or without a leading `=`), for example
`defineLambda("FACTORIAL", "LAMBDA(n, IF(n<=1, 1, n*FACTORIAL(n-1)))")`.
The lambda may call itself by name. Formulas invoke it as
`FACTORIAL(6)`. `defineLambda` throws when the formula does not
evaluate to a lambda. `defineName` also accepts a `LambdaValue`
directly; `MAX_LAMBDA_DEPTH` (256) bounds nested lambda
invocations ([lambda.md](lambda.md) section 5).

`snapshot()` returns a write-oriented view of the workbook: every
stored cell with its formula, current value, and number format, plus
tables and defined names. It is the input model of the XLSX writer
(section 6).

## 3. Sheet

`wb.sheet(name)` returns a `Sheet` bound to one worksheet:

```ts
class Sheet {
  readonly name: string;
  setCell(address: CellAddress | string, value: CellInput): void;
  setFormula(address: CellAddress | string, formula: string): void;
  getValue(address: CellAddress | string): CellValue;
  getNumber(address: CellAddress | string): number | undefined;
  getString(address: CellAddress | string): string | undefined;
  getBoolean(address: CellAddress | string): boolean | undefined;
  getFormula(address: CellAddress | string): string | undefined;
  setNumberFormat(address: CellAddress | string, format: string | undefined): void;
  getNumberFormat(address: CellAddress | string): string | undefined;
  merge(range: string): this;
  unmerge(range: string): this;
  merges(): string[];
  freezePanes(cell: string | undefined): this;
  frozenPanes(): string | undefined;
  setColumnWidth(column: string | number, width: number | undefined): this;
  getColumnWidth(column: string | number): number | undefined;
  setRowHeight(row: number, height: number | undefined): this;
  getRowHeight(row: number): number | undefined;
  addTable(name: string, ref: string, options?: AddTableOptions): TableInfo;
  tables(): TableInfo[];
  appendTableRow(name: string, values: readonly CellInput[]): number;
}
```

`getNumber`, `getString`, and `getBoolean` return the cell value
when it has the named kind and `undefined` otherwise; they do not
coerce. Use `getValue` when the error code matters. Formula
coercion rules are specified in
[formula-language.md](formula-language.md) section 5.

Sheet layout methods (`merge`, `unmerge`, `merges`,
`freezePanes`, `frozenPanes`, `setColumnWidth`, `getColumnWidth`,
`setRowHeight`, `getRowHeight`) are specified in
[xlsx.md](xlsx.md) section 3. Column widths are in Excel
character units; row heights are in points. Merging clears
covered cells, and writes to covered cells throw. Layout
methods throw on malformed ranges, overlapping merges or tables,
and invalid dimensions.

## 4. Recalculation

The workbook maintains a dependency graph over cell, range, spill,
3D, and structured references. Writing a cell re-evaluates only its
transitive dependents; reading a clean cell returns its cached
value.

Volatile functions (NOW, TODAY, RAND, RANDBETWEEN, RANDARRAY,
INDIRECT, OFFSET) follow the policy of
[formula-language.md](formula-language.md) section 4.1: a cell
whose formula contains a volatile function, and every cell that
depends on it transitively, is dirty after any workbook change
and at the start of every `recalculate()` pass, so it
re-evaluates on next read. `WorkbookOptions.volatileRecalc`
(default true) disables this rule; with false, volatile cells
re-evaluate only when a precedent changes. The targets resolved
by INDIRECT and OFFSET are precedents in both modes and are
re-derived after each evaluation.

Circular references evaluate to `#CYCLE!`; evaluation always
terminates.

## 5. Function registry

`defaultRegistry()` returns a registry with the 157 built-in
functions catalogued in [functions.md](functions.md). Custom
functions are defined with `defineFunction`, `defineLazyFunction`,
or `defineArrayFunction` and registered into a registry passed as
`WorkbookOptions.functions`:

```ts
const registry = defaultRegistry();
registry.register(
  defineFunction({
    name: "DOUBLE",
    args: ["number"] as const,
    impl: (_ctx, n) => num(n * 2),
  }),
);
const wb = new Workbook({ functions: registry });
```

Argument kinds are `"number"`, `"string"`, `"boolean"`, `"value"`,
`"range"`, `"numbers"`, and `"any"`. The argument-kind tuple
determines the implementation parameter types at compile time.
Lazy functions receive unevaluated argument nodes and an
`EvalContext` with `evaluate`, `resolveRef`, `readRange`, and
`formulaAt`. Array functions receive evaluated arguments and return
an `EvalValue` that may be a range, which spills.

## 6. XLSX input and output

```ts
function readXlsx(data: Uint8Array): XlsxWorkbookData;
function workbookFromXlsx(data: Uint8Array, options?: WorkbookOptions): Workbook;
function workbookToXlsx(wb: Workbook): Uint8Array;
```

`readXlsx` parses workbook structure, shared strings, cells with
formulas and cached values, number formats, defined names, and
tables. `workbookFromXlsx` loads the result as a live workbook.
`workbookToXlsx` recalculates and serializes the workbook; output
bytes are reproducible for identical workbooks. Supported parts and
limitations are specified in [xlsx.md](xlsx.md).

## 7. Feature documents

| Document                                   | Subject                                              |
| ------------------------------------------ | ---------------------------------------------------- |
| [formula-language.md](formula-language.md) | Formula grammar, references, operators, coercion     |
| [dynamic-arrays.md](dynamic-arrays.md)     | Spilling, obstruction, broadcasting, array functions |
| [lambda.md](lambda.md)                     | LET, LAMBDA, and higher-order functions              |
| [functions.md](functions.md)               | Function catalog by category                         |
| [tables.md](tables.md)                     | Excel Tables and structured references               |
| [xlsx.md](xlsx.md)                         | XLSX reader and writer                               |
| [performance.md](performance.md)           | Benchmark workloads and guarantees                   |

Runnable examples are in [examples/](../examples/); each example is a
standalone program that prints its results, and the test suite executes
every example and asserts its output.

## 8. API stability

The public API is exactly the set of names exported from the
package root (`calcforge`). It has two layers:

| Layer     | Contents                                                                                                                                                                                  |
| --------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Primary   | `Workbook`, `Sheet`, `WorkbookBuilder`, `WorkbookOptions`, the value model (`CellValue`, `EvalValue`, `RangeValue`, error values and codes), tables, XLSX input and output                |
| Low-level | Formula parser and AST (`parseFormula`, `Node`, `collectPrecedents`), `Evaluator` and `WorkbookReader`, address utilities, the function registry and definition helpers, date conversions |

Anything not exported from the package root is internal and may
change or disappear in any release. Internal modules are not
reachable through the package exports map. Within the 0.x series,
public API removals are recorded in the changelog under a Removed
heading; the 1.0.0 release freezes both layers.

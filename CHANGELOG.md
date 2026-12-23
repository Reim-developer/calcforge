# Changelog

## 0.6.1 - 2026-12-24

### Security

- Fixed a denial of service in TEXT() fraction formats: a crafted
  format string could block evaluation for seconds or exhaust
  memory when a cell value was read. The same class of issue was
  fixed in wildcard matching (criteria and SEARCH) and in
  numeric-text parsing. Reported by F1Security Team HLML
  (@HLMLSAMDO); see the GitHub security advisory for details.
  Upgrading from 0.3.0-0.6.0 is recommended for any application
  that evaluates workbooks or formulas it does not control.

## 0.6.0 - 2026-12-10

### Added

- LET and LAMBDA with lexical environments: sequential LET
  bindings (eager evaluation; an error binding propagates),
  closures capturing their defining environment, optional
  LAMBDA parameters with ISOMITTED, and invocation through
  immediate calls, LET-bound names, defined names, and cell
  references. A lambda cell displays `#CALC!` until invoked.
  Recursion through defined names or LET-bound names is
  bounded at 256 nested invocations (`#CALC!` beyond).
  `Workbook.defineLambda` defines a named lambda from formula
  text. The higher-order array functions MAP, REDUCE, SCAN,
  BYROW, BYCOL, and MAKEARRAY complete the family (166
  functions). LET/LAMBDA formulas and lambda defined names
  round-trip through XLSX with `_xlfn.` storage. Precedents
  flow through LET bindings and named-lambda bodies, and
  volatile lambda bodies make callers volatile-affected.
  Specified in docs/lambda.md.

- A property-based fuzz suite (fast-check) now runs with the
  test suite: parser robustness and AST round-trips, evaluator
  soundness and incremental-vs-rebuild recalculation
  consistency over generated workbooks, XLSX reader behavior
  under mutated and hostile inputs, and XLSX round-trip value
  preservation and byte determinism.

### Changed

- Circularity is determined from precedents, as in Excel: a
  cycle through an untaken `IF` branch is still a cycle, cycle
  membership no longer depends on evaluation order, and an
  intersection's precedents are its overlap only (an
  intersection of ranges on different sheets is the constant
  `#NULL!` with no precedents). Structured references resolve
  to the rectangle they read for cycle detection, so a
  totals-row `SUBTOTAL` over a data column is not a cycle.
  Overlapping spills resolve deterministically: the anchor
  earlier in row-major order owns shared cells.

### Fixed

- Deeply nested formulas (parentheses, unary operators, array
  constants, call nesting) overflowed the host stack; nesting
  and expression depth are now capped and report a parse
  error. Dependency chains of any length evaluate iteratively
  instead of overflowing the stack, and recalculation is
  linear in chain length.
- Resource bounds: range reads beyond 8,388,608 cells, array
  constructions beyond the spill cap, and text growth beyond
  32,767 characters now return cap errors instead of
  exhausting memory or hanging.
- The XLSX reader enforces decompressed-size limits (zip
  bombs fail with a typed error), scans sheet XML in linear
  time, tolerates invalid entities and malformed cell
  addresses, and bounds defined-name resolution and layout
  data. Limits are specified in docs/xlsx.md.
- Spill and cycle correctness under adversarial shapes:
  spill cycles through range reads, overlapping spill anchors
  converging instead of ping-ponging or hanging, dirty
  propagation reaching anchors inside other spills, dynamic
  precedents (`INDIRECT`, `OFFSET`) re-evaluating when cycle
  membership changes, writes into spill-covered cells ending
  coverage immediately, obstructed spills sustaining no cycle
  through their own coverage, and spill-cycle anchors
  round-tripping through XLSX with their covered content
  intact.
- An invalid `LET` or `LAMBDA` name reports `#NAME?` instead
  of being misread as a self-reference cycle.

## 0.5.0 - 2026-12-10

### Added

- XMATCH with the full XLOOKUP mode set (exact, next-smaller,
  next-larger, wildcard; forward, reverse, and binary search).
  XLOOKUP is completed to match: binary search modes, invalid
  modes rejected with `#VALUE!`, type-strict exact matching with
  wildcards only in wildcard mode, multi-column return arrays
  spilling a row, and array lookup values spilling one result
  per element.

- TEXTSPLIT, TEXTBEFORE, and TEXTAFTER. TEXTSPLIT spills by
  column and row delimiters (arrays of delimiters allowed,
  empty delimiter splits into characters), pads ragged rows
  with `#N/A` or a given pad value, and can ignore empty
  pieces. TEXTBEFORE and TEXTAFTER count delimiter occurrences
  from either end, accept delimiter arrays, and support
  match-end and if-not-found fallbacks.

- Sheet layout: merged cells, freeze panes, custom column
  widths, and custom row heights, in the API (`merge`,
  `unmerge`, `merges`, `freezePanes`, `frozenPanes`,
  `setColumnWidth`, `getColumnWidth`, `setRowHeight`,
  `getRowHeight` on Workbook and Sheet) and in XLSX
  round-trips. Merging keeps the top-left content and clears
  covered cells, which then read as empty and reject writes;
  merged cells obstruct spills.

### Changed

- Examples are now standalone programs that print their results
  (expected values in trailing comments) instead of assertion
  scripts; the test suite executes each example and asserts its
  output. The library's internals were reorganized by
  responsibility (dependency graph, recalculation, spills, table
  engine, layout, reference resolution, lexer, search, and
  format-mask modules); library behavior is unchanged.

- Criteria matching now follows Excel's criteria semantics
  throughout the COUNTIF/SUMIF family: text criteria that parse
  as numbers or dates match numeric text cells, relational
  criteria compare empty cells as 0, date text criteria compare
  against date serials, dimension checks compare shapes (a 2x2
  range against a 1x4 range is `#VALUE!`), SUMIFS-family sum
  ranges must match the criteria dimensions, SUMIF and
  AVERAGEIF resize their sum range from its top-left cell,
  wildcard escapes (`~*`) match literally, and array criteria
  spill one result per criterion. Previously several of these
  cases silently produced wrong counts or sums.

- Empty-cell references materialize as Excel does: a formula whose
  scalar result is the empty value now stores 0 (`=A1` over a blank
  cell holds 0, and downstream references observe 0). Previously
  the empty value was stored, so COUNT over such a result cell
  reported 0 and ISBLANK reported TRUE. Range reads still preserve
  emptiness for aggregates and blank-counting functions; spilled
  blanks already materialized to 0.

## 0.4.0 - 2026-12-10

### Added

- INDIRECT: resolves A1 or R1C1 reference text (sheet-qualified
  references, ranges, defined names, table names) at evaluation
  time; invalid text evaluates to `#REF!`. The function library
  now totals 153 functions.
- Intersection (space) and union (comma in parentheses) reference
  operators. Empty intersections evaluate to `#NULL!`; unions
  stack their areas and feed aggregates; INDEX selects a union
  area with `area_num`. The union operator written by LibreOffice
  XLSX export (`~`) is accepted.
- Volatile recalculation policy: cells containing volatile
  functions (NOW, TODAY, RAND, RANDBETWEEN, RANDARRAY, INDIRECT,
  OFFSET), and their transitive dependents, re-evaluate on every
  recalculation pass and after every workbook change.
  `WorkbookOptions.volatileRecalc: false` restores purely
  dependency-driven recalculation. INDIRECT and OFFSET targets
  become real precedents and are re-derived after each
  evaluation, so re-targeting leaves no stale dependencies.
- Public exports `UnaryOp`, `ERROR_CODES`, `isErrorCode`,
  `RangeArea`, and `ResolvedRef`, completing types already
  referenced by the public surface.

### Changed

- OFFSET is volatile and returns its range: `SUM(OFFSET(...))`
  sums the whole rectangle and OFFSET results spill. Results
  outside the sheet bounds evaluate to `#REF!`.
- `defineName` re-evaluates formulas that reference the name.

### Removed

- Leaked internal helpers are no longer exported from the package
  root: `compareValues`, `numberToText`, `parseNumberText`,
  `scalarize`, `toBoolean`, `toNumber`, `toText`, `Interner`,
  `sharedInterner`, `assertNever`, `rangeAt`, `toCellValue`,
  `inflate`, `unzip`, and `ZipEntry`. `ZipError` remains public.
  The public API is the package-root export set (92 names);
  anything else is internal. See docs/api.md section 8.

## 0.3.0 - 2026-12-10

### Added

- XLSX writer: `workbookToXlsx` serializes workbooks with formulas
  and cached values, array formulas for spill anchors, shared
  strings, number formats, defined names, and table parts. Output
  bytes are reproducible. The reader now imports number formats
  and defined names.
- Excel Tables: `addTable`/`appendTableRow` API, totals-row
  functions, table expansion on writes below the table, and
  structured references (`Sales[Qty]`, `[#All]`, `[#Totals]`,
  this-row `@` forms, column ranges, escaped column names). XLSX
  table parts read and write.
- 3D sheet-span references (`Jan:Mar!A1`), including whole-column
  and whole-row forms.
- SUBTOTAL (codes 1-11 and 101-111) with nested-SUBTOTAL
  exclusion. The function library now totals 152 functions.
- Per-cell number formats (`setNumberFormat`/`getNumberFormat`).
- Husky pre-commit hook running lint-staged over staged files.

### Fixed

- TEXT renders month and weekday names (`mmmm`, `dddd`), fraction
  formats (`?/?`), time-only formats, AM/PM, and elapsed-time
  codes; `?` digit placeholders and quoted literals are honored.

## 0.2.0 - 2026-12-09

### Added

- Dynamic arrays with spilling: array results occupy the adjacent
  cells, `#SPILL!` on obstruction with recovery, dynamic resize, and
  the spill-range operator (`A1#`). Spill-induced cycles evaluate to
  `#CYCLE!`.
- Dynamic-array functions: FILTER, SORT, SORTBY, UNIQUE, SEQUENCE,
  RANDARRAY, TAKE, DROP, HSTACK, VSTACK, TRANSPOSE. IF, IFS, IFERROR,
  IFNA, SWITCH, and CHOOSE evaluate element-wise over arrays; scalar
  functions lift over array arguments with `#N/A` padding on
  mismatched dimensions. INDEX returns whole rows and columns for the
  zero-index forms.
- XLSX reader: array-formula ranges are reported as `arrayRef`, and
  `workbookFromXlsx` loads array formulas as live spilling formulas.

### Changed

- ZIP and inflate are provided by fflate, the package's single runtime
  dependency. Corrupt input throws the typed `ZipError`.
- The build uses tsup for dual ESM/CJS output with declarations.

## 0.1.0 - 2026-12-09

### Added

- Workbook engine with dependency-graph recalculation, cycle detection
  (`#CYCLE!`), and volatile-function recalculation policy.
- Formula parser: A1 and R1C1 references, ranges, whole-column and
  whole-row ranges, sheet-qualified references, array constants, array
  broadcasting.
- 140 Excel-compatible functions across math, logical, text, lookup,
  statistical, date/time, and information families. Unknown functions
  evaluate to `#NAME?`.
- Typed function registry: implementation signatures derive from
  argument-kind tuples at compile time.
- XLSX reader: workbook structure, shared strings, formulas, cached
  values. Dependency-free ZIP and inflate implementation.
- Excel 1900 date serials including the fictitious 1900-02-29.
- Dual ESM and CJS builds with TypeScript declarations. Zero runtime
  dependencies.

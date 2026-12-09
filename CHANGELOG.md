# Changelog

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

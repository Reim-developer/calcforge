# Changelog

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

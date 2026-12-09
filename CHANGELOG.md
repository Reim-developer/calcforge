# Changelog

## Unreleased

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

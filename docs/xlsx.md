# XLSX reader and writer

This document specifies XLSX input and output: the parts read and
written, the round-trip guarantees, and the stated limitations.
Examples are executed in [examples/xlsx.ts](../examples/xlsx.ts)
and [examples/xlsx-write.ts](../examples/xlsx-write.ts).

## 1. Reading

`readXlsx(bytes)` parses:

| Part                       | Content                                                             |
| -------------------------- | ------------------------------------------------------------------- |
| `xl/workbook.xml`          | Sheet names and order; defined names                                |
| `xl/worksheets/sheetN.xml` | Cells: formulas, cached values, array-formula ranges, style indexes |
| `xl/sharedStrings.xml`     | Shared strings (rich-text runs concatenated)                        |
| `xl/styles.xml`            | Number formats (custom `numFmt` entries and built-in ids)           |
| `xl/tables/tableN.xml`     | Tables: name, reference, columns, totals-row functions, style name  |

`XlsxWorkbookData` exposes `sheets`, `cells` (sheet, address,
formula, cached value, number format, array range), `tables`, and
`definedNames`. Malformed ZIP input throws the typed `ZipError`.

`workbookFromXlsx(bytes, options?)` loads the parsed data as a
live workbook: formulas become live, array formulas load as
spilling formulas (covered cells are recreated by the spill, not
stored as literals), number formats apply to their cells, tables
register, and defined names resolve. Reference-form defined names
(`Sheet1!$A$1`) import as their current values; the name store
holds values, so such names do not track later edits. A table
definition that fails validation is skipped; its cells remain
loaded as ordinary cells.

Stored formulas with future-function prefixes (`_xlfn.`,
`_xlfn._xlws.`) are normalized to plain function names on import.

## 2. Writing

`workbookToXlsx(wb)` recalculates the workbook and serializes:

| Part                       | Content                                                                                                                                         |
| -------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------- |
| `xl/workbook.xml`          | Sheets in order; defined names as literal definitions                                                                                           |
| `xl/worksheets/sheetN.xml` | Cells with formulas and cached values; array formulas (`t="array"`) for spill anchors; spill-covered cells with projected values; style indexes |
| `xl/sharedStrings.xml`     | Literal strings (formula string results use inline `t="str"`)                                                                                   |
| `xl/styles.xml`            | Number formats: built-in ids where the code is a built-in, custom ids from 164 otherwise                                                        |
| `xl/tables/tableN.xml`     | One part per table, referenced from its sheet                                                                                                   |

Computed totals cells are written as SUBTOTAL formulas (section 4
of [tables.md](tables.md)). Post-2007 functions gain `_xlfn.`
prefixes; dynamic-array functions gain `_xlfn._xlws.`. The
workbook requests full recalculation on load
(`calcPr fullCalcOnLoad="1"`), so readers that honor it recompute
from the formulas rather than trusting cached values.

ZIP entries carry a constant timestamp. Writing the same workbook
twice produces identical bytes.

## 3. Round-trip guarantees

For any workbook `wb`:

- `workbookFromXlsx(workbookToXlsx(wb))` preserves cell values,
  formula presence, number formats, tables, and defined names.
  Date cells round-trip as serial numbers with their date number
  format.
- Files written by `workbookToXlsx` open in Excel and LibreOffice
  and recalculate to the same values, subject to each reader's
  function coverage (for example, LibreOffice 24.2 does not
  implement SORT and reports `#NAME?` for it).

Both properties are gated in the test suite: every corpus workbook
is loaded, written, reloaded, and compared cell by cell, and
calcforge-written fixtures are recalculated by LibreOffice and
compared against calcforge evaluation.

## 4. Limitations

The following are not modeled and do not round-trip:

- Cell styling beyond number formats (fonts, fills, borders,
  alignment), column widths, row heights, freeze panes, filters,
  conditional formatting, data validation, charts, images, and
  print settings. Table style names are carried as names only.
- Merged cells, comments, hyperlinks, and external links.
- Sheet visibility states and workbook views; all sheets write as
  visible.
- An obstructed spill writes its formula with a `#SPILL!` cached
  value and no array range; a reader that recalculates without
  obstruction semantics may produce the array instead.
- Formulas that fail to parse write with a `#NAME?` cached value.
- Reference-form defined names import as values (section 1) and
  write back as literal definitions.

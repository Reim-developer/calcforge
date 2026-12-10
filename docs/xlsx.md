# XLSX reader and writer

This document specifies XLSX input and output: the parts read and
written, the round-trip guarantees, and the stated limitations.
Examples are executed in [examples/xlsx.ts](../examples/xlsx.ts),
[examples/xlsx-write.ts](../examples/xlsx-write.ts), and
[examples/xlsx-layout.ts](../examples/xlsx-layout.ts).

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
formula, cached value, number format, array range), `tables`,
`definedNames`, and `layout` (per-sheet merged ranges, frozen
panes, custom column widths, and custom row heights). Malformed
ZIP input throws the typed `ZipError`.

`workbookFromXlsx(bytes, options?)` loads the parsed data as a
live workbook: formulas become live, array formulas load as
spilling formulas (covered cells are recreated by the spill, not
stored as literals), number formats apply to their cells, tables
register, and defined names resolve. Reference-form defined names
(`Sheet1!$A$1`) import as their current values; the name store
holds values, so such names do not track later edits. A table
definition that fails validation is skipped; its cells remain
loaded as ordinary cells. Merged ranges register before tables,
mirroring Excel's mutual exclusion; a malformed or conflicting
merge is skipped the same way.

Stored formulas with future-function prefixes (`_xlfn.`,
`_xlfn._xlws.`) are normalized to plain function names on import.

## 2. Writing

`workbookToXlsx(wb)` recalculates the workbook and serializes:

| Part                       | Content                                                                                                                                                                                                                    |
| -------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `xl/workbook.xml`          | Sheets in order; defined names as literal definitions                                                                                                                                                                      |
| `xl/worksheets/sheetN.xml` | Cells with formulas and cached values; array formulas (`t="array"`) for spill anchors; spill-covered cells with projected values; style indexes; merged ranges, frozen panes, custom column widths, and custom row heights |
| `xl/sharedStrings.xml`     | Literal strings (formula string results use inline `t="str"`)                                                                                                                                                              |
| `xl/styles.xml`            | Number formats: built-in ids where the code is a built-in, custom ids from 164 otherwise                                                                                                                                   |
| `xl/tables/tableN.xml`     | One part per table, referenced from its sheet                                                                                                                                                                              |

Computed totals cells are written as SUBTOTAL formulas (section 4
of [tables.md](tables.md)). Post-2007 functions gain `_xlfn.`
prefixes; dynamic-array functions gain `_xlfn._xlws.`. The
workbook requests full recalculation on load
(`calcPr fullCalcOnLoad="1"`), so readers that honor it recompute
from the formulas rather than trusting cached values.

ZIP entries carry a constant timestamp. Writing the same workbook
twice produces identical bytes.

## 3. Sheet layout

Each sheet carries layout state, set through the API and
round-tripped through XLSX:

- **Merged cells.** `merge(range)` merges a rectangle of at
  least two cells. The top-left cell keeps its content; covered
  cells are cleared, read as empty, and reject writes (writes
  throw). References to covered cells observe the empty value.
  Merges reject overlap with other merges and with tables, and
  merged cells obstruct spills, including a spill from the merge
  anchor over its own covered cells. `unmerge(range)` removes a
  merge (the range must match exactly); `merges()` lists merged
  ranges in A1 form.
- **Freeze panes.** `freezePanes(cell)` freezes the rows above
  and the columns left of the given cell (for example `"B2"`
  freezes row 1 and column A); `freezePanes(undefined)` or
  `"A1"` clears the freeze. `frozenPanes()` returns the
  top-left unfrozen cell.
- **Column widths.** `setColumnWidth(column, width)` sets a
  custom width in Excel character units (the width of the digit
  "0" in the standard font); the column is given as letters or a
  1-based number. `getColumnWidth(column)` reads it back;
  `undefined` clears it.
- **Row heights.** `setRowHeight(row, height)` sets a custom
  height in points; `getRowHeight(row)` reads it back;
  `undefined` clears it.

The same methods exist on `Workbook` with a leading sheet
argument. Layout has no calculation effect beyond merge
semantics. Hidden rows and columns are not modeled: a hidden
column imports as a width only when the file stores a positive
custom width for it, and the hidden flag itself does not
round-trip.

## 4. Round-trip guarantees

For any workbook `wb`:

- `workbookFromXlsx(workbookToXlsx(wb))` preserves cell values,
  formula presence, number formats, tables, defined names, and
  sheet layout (merged ranges, frozen panes, custom column
  widths, and custom row heights). Date cells round-trip as
  serial numbers with their date number format.
- Files written by `workbookToXlsx` open in Excel and LibreOffice
  and recalculate to the same values, subject to each reader's
  function coverage (for example, LibreOffice 24.2 does not
  implement SORT and reports `#NAME?` for it).

Both properties are gated in the test suite: every corpus workbook
is loaded, written, reloaded, and compared cell by cell, and
calcforge-written fixtures are recalculated by LibreOffice and
compared against calcforge evaluation.

## 5. Limitations

The following are not modeled and do not round-trip:

- Cell styling beyond number formats (fonts, fills, borders,
  alignment), filters, conditional formatting, data validation,
  charts, images, and print settings. Table style names are
  carried as names only. Hidden rows and columns (section 3).
- Sheet visibility states and workbook views; all sheets write as
  visible.
- Comments, hyperlinks, and external links.
- An obstructed spill writes its formula with a `#SPILL!` cached
  value and no array range; a reader that recalculates without
  obstruction semantics may produce the array instead.
- Formulas that fail to parse write with a `#NAME?` cached value.
- Reference-form defined names import as values (section 1) and
  write back as literal definitions.

## 6. Input limits

The reader bounds hostile input; exceeding a limit fails with
`ZipError` or skips the offending construct, never with an
unbounded allocation:

| Limit                               | Value   |
| ----------------------------------- | ------- |
| ZIP entries per archive             | 4,096   |
| Decompressed size per ZIP entry     | 128 MiB |
| Total decompressed size per archive | 256 MiB |
| Merges read per sheet               | 50,000  |

Invalid numeric character references in XML decode to the
Unicode replacement character. Array-formula ranges beyond the
engine's materialization cap (8,388,608 cells) do not mark
covered cells.

# Tables and structured references

This document specifies Excel Tables: the table model, structured
references, totals-row semantics, and expansion. Examples are
executed in [examples/tables.ts](../examples/tables.ts).

## 1. Table model

A table is a named rectangular range on one sheet with:

- an optional header row (the first row of the rectangle),
- a data body (the rows between header and totals),
- an optional totals row (the last row of the rectangle),
- one column definition per column: a name and an optional
  totals-row function,
- an optional style name, carried through XLSX round-trips.

Table names are unique across the workbook, case-insensitively.
A valid name starts with a letter, underscore, or backslash,
continues with letters, digits, periods, and underscores, and is
not an A1 or R1C1 reference. Tables on one sheet must not overlap.

## 2. API

```ts
wb.addTable(sheet, name, ref, options?): TableInfo;
wb.getTable(name): TableInfo | undefined;
wb.tables(): TableInfo[];
wb.appendTableRow(name, values): number; // returns the new row
```

`ref` is an A1 range covering the full rectangle, header and
totals rows included: `"A1:C5"` with `totalsRow: true` has data in
rows 2-4 and totals in row 5. `AddTableOptions` fields:

| Field       | Default | Meaning                                            |
| ----------- | ------- | -------------------------------------------------- |
| `headerRow` | `true`  | First row holds column names                       |
| `totalsRow` | `false` | Last row is the totals row                         |
| `columns`   | derived | Column names or `{ name, totalsFunction }` objects |
| `styleName` | none    | Table style name for XLSX output                   |

When `columns` is omitted and `headerRow` is true, names are read
from the header cells (empty headers become `Column1`, `Column2`,
...; duplicates gain a numeric suffix). When `headerRow` is false,
columns are named `Column1`, `Column2`, ...

`TableInfo` reports `name`, `sheet`, `ref`, `headerRow`,
`totalsRow`, `columns`, and `styleName`. `addTable` throws on an
invalid or duplicate name, a malformed reference, a column-count
mismatch, or overlap with an existing table.

Renaming a header cell renames its column; structured references
resolve against current names, so a reference to the old name
evaluates to `#REF!` after a rename.

## 3. Structured references

A structured reference names a table region. `Table` below is the
table name; `Col` is a column name.

| Form                           | Region                                                   |
| ------------------------------ | -------------------------------------------------------- |
| `Table[Col]`                   | Data body of one column                                  |
| `Table[[#Data],[Col]]`         | Data body of one column (explicit)                       |
| `Table[[#All],[Col]]`          | Header, data, and totals of one column                   |
| `Table[[#Headers],[Col]]`      | Header cell of one column                                |
| `Table[[#Totals],[Col]]`       | Totals cell of one column                                |
| `Table[#Data]`                 | Whole data body                                          |
| `Table[#All]`                  | Whole table rectangle                                    |
| `Table[#Headers]`              | Header row                                               |
| `Table[#Totals]`               | Totals row                                               |
| `Table[[#Data],[Col1]:[Col2]]` | Data body of a column range                              |
| `Table[@Col]`                  | This-row cell of one column                              |
| `Table[[#This Row],[Col]]`     | This-row cell (explicit form)                            |
| `[@Col]`, `[[#Data],[Col]]`    | Unqualified forms; the table containing the formula cell |

Resolution rules:

- Column names match case-insensitively. Special characters in
  column names (`[`, `]`, `#`, `@`, `'`) are escaped with a leading
  apostrophe: a column named `Qty [kg]` is referenced as
  `Table[Qty '[kg']]`.
- This-row references resolve against the formula cell's row. The
  row must lie in the data body or on the totals row; otherwise
  the result is `#VALUE!`. Unqualified references outside any table
  evaluate to `#VALUE!`.
- An unknown table or column evaluates to `#REF!`. `[#Totals]`
  without a totals row and `[#Headers]` without a header row
  evaluate to `#REF!`. A data reference over an empty data body
  evaluates to `#REF!`.
- Structured references participate in the dependency graph: any
  edit inside the table rectangle re-evaluates formulas that
  reference the table.

## 4. Totals row

Each column may declare a `totalsFunction`: `sum`, `average`,
`count`, `countNums`, `max`, `min`, `stdDev`, `var`, or `none`.
The totals cell computes the function over the column's data body
with aggregate coercion ([formula-language.md](formula-language.md)
section 5.5): `count` counts non-empty cells, `countNums` counts
numbers, `stdDev` and `var` are sample statistics. An explicit
formula or literal in a totals cell overrides the computed value.
Data edits re-evaluate totals cells and their dependents.

In XLSX files, computed totals cells are stored as SUBTOTAL
formulas, matching Excel. SUBTOTAL (codes 1-11 and 101-111) is
available in formulas directly; cells containing SUBTOTAL formulas
are excluded from outer SUBTOTAL ranges.

## 5. Expansion

Writing a non-empty value into the row directly below the table
inserts a data row above the totals row; the written value lands
in the inserted row and the totals row shifts down. To append a
complete row through the API, use `appendTableRow`, which inserts
the row and writes the values across the columns:

```ts
const row = wb.appendTableRow("Sales", ["plum", 7, 40]);
```

Writing into the totals row itself sets custom totals content and
does not expand the table. Clearing cells never expands the table.

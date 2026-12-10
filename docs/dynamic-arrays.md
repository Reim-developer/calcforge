# Dynamic arrays

This document specifies dynamic-array evaluation: spilling,
obstruction and recovery, broadcasting, and the spill-range
operator. Examples are executed in
[examples/dynamic-arrays.ts](../examples/dynamic-arrays.ts).

## 1. Spilling

A formula whose result is an array spills: the formula cell (the
anchor) displays the top-left element, and the remaining elements
occupy the adjacent cells down and right. Spilled cells hold no
formula of their own; reading one yields the projected element.
Empty elements of the array display as 0 in spilled cells.

```ts
sheet.setFormula("B1", "=SORT(A1:A3)"); // spills into B1:B3
sheet.setFormula("C1", "=SUM(B1#)"); // sums the spill range
```

The spill-range operator `B1#` denotes the full current spill
rectangle of the array anchored at B1. When B1 holds no spilling
array, `B1#` evaluates to `#REF!`. The spill range resizes with
the array: `SUM(B1#)` tracks growth and shrinkage.

## 2. Obstruction and recovery

A spill is obstructed when any cell of its rectangle (other than
the anchor) holds a literal, a formula, or another spill. An
obstructed anchor evaluates to `#SPILL!` and writes nothing.
Clearing the obstruction recovers the spill on the next
recalculation. A spill whose rectangle reaches outside the sheet
bounds is obstructed.

When two spill rectangles overlap, the anchor earlier in
row-major order (topmost, then leftmost) owns the shared cells
and the later anchor is obstructed, independent of evaluation
order.

When a spill shrinks, the vacated cells become empty. When it
grows into newly freed cells, they join the spill.

## 3. Cycles through spills

If evaluating an anchor requires the value of a cell inside its own
spill rectangle, the anchor and the cycle evaluate to `#CYCLE!`.
The same applies when a formula reads its own spill range, directly
or through dependents.

## 4. Broadcasting

Operators and scalar functions lift over arrays element-wise:

- A scalar combined with an array applies to every element.
- Two arrays combine element-wise. A dimension of size 1 repeats
  to match the other operand. Mismatched dimensions pad the
  shorter side with `#N/A`.
- IF, IFS, IFERROR, IFNA, SWITCH, and CHOOSE evaluate element-wise
  when any argument is an array, evaluating only the taken branch
  per element.

INDEX with a zero row or column returns the whole column or row:
`INDEX(A1:B3, 0, 2)` is the second column as an array.

## 5. Array functions

| Function                                                | Result                                                  |
| ------------------------------------------------------- | ------------------------------------------------------- |
| `FILTER(array, include, [if_empty])`                    | Rows (or columns) of array where include is TRUE        |
| `SORT(array, [sort_index], [sort_order], [by_col])`     | Sorted array                                            |
| `SORTBY(array, by_array, [sort_order], ...)`            | Array sorted by corresponding arrays                    |
| `UNIQUE(array, [by_col], [exactly_once])`               | Distinct rows (or columns)                              |
| `SEQUENCE(rows, [columns], [start], [step])`            | Generated sequence                                      |
| `RANDARRAY([rows], [columns], [min], [max], [integer])` | Random array (volatile)                                 |
| `TAKE(array, rows, [columns])`                          | Leading rows/columns; negative counts take from the end |
| `DROP(array, rows, [columns])`                          | Array without leading rows/columns                      |
| `HSTACK(array1, ...)`                                   | Horizontal concatenation, `#N/A` padding                |
| `VSTACK(array1, ...)`                                   | Vertical concatenation, `#N/A` padding                  |
| `TRANSPOSE(array)`                                      | Transposed array                                        |

SEQUENCE and RANDARRAY results are capped at 8,388,608 cells;
requests beyond the cap evaluate to `#SPILL!`.

## 6. Implicit intersection

Where a scalar is required and an array is supplied outside a
spilling context, the value at the intersection of the array with
the formula cell's row and column is used. When the formula cell
does not intersect the array, the result is `#VALUE!`. Aggregate
functions and array-aware functions consume arrays whole and do not
intersect.

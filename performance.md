# Performance

## Claims

1. Single-formula evaluation is comparable to fast-formula-parser on
   shared operations.
2. A 1000-cell dependency chain recalculates in single-digit
   milliseconds after one input change.

## Measurements

Node.js v24, shared-CPU virtual machine. Wall-clock variance on this
machine is large; ratios within a run are the meaningful figure.
`scripts/bench.mjs` reproduces the table.

| Operation                                              | calcforge   | fast-formula-parser | @formulajs/formulajs                         |
| ------------------------------------------------------ | ----------- | ------------------- | -------------------------------------------- |
| `SUM(A1:A10)+AVERAGE(A1:A10)` evaluation               | 62-67 us/op | 68-81 us/op         | n/a (no cell engine)                         |
| `SUM(A1:A10)` evaluation                               | 34-40 us/op | n/a                 | 1-2 us/op (direct call, no parsing or cells) |
| Parse and evaluate `IF(SUM(A1:A10)>100,"big","small")` | 47-58 us/op | n/a                 | n/a                                          |
| 1000-cell chain recalculation, 1 input change          | 4.8-8.6 ms  | n/a                 | n/a                                          |

formulajs figures are direct function calls over JavaScript arrays; they
exclude parsing, cell resolution, and recalculation, and are included
only as a lower bound for the arithmetic itself.

## Method

Each operation runs a warm-up call, then a fixed iteration count timed
with `process.hrtime.bigint()`. Ranges are 10 cells. The chain workbook
is `A1` as input and `A2..A1000` as `=A{r-1}+1`; each iteration changes
`A1` and recalculates. Reproduce with:

```sh
npm run build
node scripts/bench.mjs
```

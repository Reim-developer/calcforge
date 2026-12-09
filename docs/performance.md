# Performance

This document defines the benchmark workloads, the commands that
run them, the environment details required to interpret results,
and the algorithmic guarantees the library makes.

## Guarantees (device-independent)

These properties hold regardless of hardware:

- **Incremental recalculation.** Changing a cell re-evaluates only the
  cells that depend on it (transitively). Unrelated cells are not
  recomputed. The work of an update is proportional to the affected
  dependency subgraph, not to the workbook size.
- **Cycle safety.** A circular reference produces `#CYCLE!` values in
  finite time; evaluation never loops.
- **Parsing.** A formula is lexed and parsed in a single pass; parse
  time is linear in formula length. No regular expressions run over
  the input on the ASCII fast path.
- **Function dispatch.** Function names are interned to integer ids
  at parse time; dispatch is an array index, independent of the
  number of registered functions.
- **Aggregation.** SUM, AVERAGE, COUNT, and similar aggregates run in
  time linear in the number of cells in the referenced range.
- **Spilling.** Re-evaluating a spill anchor costs time linear in the
  spill size; dependents of spilled cells re-evaluate only when the
  anchor's result changes them.

## Workloads

All workloads are Vitest bench files under `tests/bench/`:

| File                              | Workload                                      | Measures                                                                  |
| --------------------------------- | --------------------------------------------- | ------------------------------------------------------------------------- |
| `tests/bench/parser.bench.ts`     | parse long formula                            | Lexer + parser throughput on a ~200-character nested formula              |
| `tests/bench/parser.bench.ts`     | parse function-call-heavy formula             | Call-node construction and name interning                                 |
| `tests/bench/parser.bench.ts`     | parse 100 small formulas                      | Per-formula fixed overhead                                                |
| `tests/bench/parser.bench.ts`     | evaluate SUM+AVERAGE over 100 cells           | Range aggregation evaluation                                              |
| `tests/bench/parser.bench.ts`     | evaluate call-heavy formula                   | Nested dispatch evaluation                                                |
| `tests/bench/recalc.bench.ts`     | 1000-cell chain, one input change             | Incremental recalculation over a deep dependency chain                    |
| `tests/bench/recalc.bench.ts`     | wide range aggregate recalc                   | Recalculation of a SUM over 1000 cells after one input change             |
| `tests/bench/recalc.bench.ts`     | 500-cell spill recalc with spill reference    | Spill re-evaluation and spill-reference dependents after one input change |
| `tests/bench/comparison.bench.ts` | calcforge vs fast-formula-parser vs formulajs | Same-session comparison on a shared formula                               |

## Running

```sh
npm ci
npm run build
npm run bench
```

`npm run bench` runs `vitest bench --run` over `tests/bench/*.bench.ts`.
Each case reports throughput (hz), mean, and percentiles. The p75
column is the most stable comparator on shared or virtualized
hardware; single samples (min/max) include scheduler and GC noise.

## Environment to record

A benchmark number without its environment is not interpretable.
Record, at minimum:

- Node.js version (`node --version`) and V8 version
- CPU model and core count
- Operating system and version
- Whether the machine was otherwise idle
- The commit or package version measured

## Comparison methodology

Comparisons against other libraries are valid only within one
session on one machine: run all contenders back to back with the
same workload, then compare ratios, not absolute times. The
comparison bench measures:

- `calcforge evaluateFormula`: parse + evaluate one formula against a
  workbook.
- `fast-formula-parser parse`: parse only (that library does not
  evaluate against a workbook), so it is a lower bound for the
  parse-plus-evaluate task, not a like-for-like total.
- `formulajs direct SUM`: a direct function call with no parsing at
  all, included as an absolute lower bound for reference.

These three numbers measure different amounts of work by design; the
bench file names each case accordingly.

# calcforge

TypeScript spreadsheet formula engine: typed workbook API, dependency-graph
recalculation, Excel-compatible function library, Excel Tables with
structured references, and XLSX reading and writing. Single runtime
dependency: fflate (ZIP/inflate for XLSX).

## Motivation

HyperFormula, previously the principal open-source spreadsheet engine for
JavaScript, changed its license in version 4.0.0 (2026-12-02) from a dual
GPLv3/commercial license to a proprietary-only license; the former `gpl-v3`
license key is invalid and functions return `#LIC!`. The GPLv3 option was
not usable in closed-source commercial products in any case, since copyleft
terms would require the derivative work to be open. calcforge provides an
Apache-2.0 spreadsheet formula engine, usable in open-source and
closed-source commercial products alike.

## Requirements

- Node.js 18 or later, or a browser with ES2022 support.
- TypeScript 5 or later for type-checked consumption (optional at runtime).

## Installation

```sh
npm install calcforge
```

## Usage

```ts
import { Workbook } from "calcforge";

const wb = new Workbook();
const sheet = wb.sheet("Sheet1");
sheet.setCell("A1", 10);
sheet.setCell("A2", 20);
sheet.setFormula("A3", "SUM(A1:A2)");
sheet.getNumber("A3"); // 30
```

Formulas use Excel syntax: A1 and R1C1 references, ranges, sheet-qualified
references, 3D sheet-span references (`Jan:Mar!A1`), structured
references (`Sales[Qty]`), intersection and union reference operators,
array constants, dynamic arrays with spilling
and the spill-range operator (`A1#`), `LET` bindings and `LAMBDA`
function values with the higher-order array functions (`MAP`,
`REDUCE`, `SCAN`, `BYROW`, `BYCOL`, `MAKEARRAY`), and the
166-function library
catalogued in [docs/functions.md](docs/functions.md). Volatile functions
(INDIRECT, OFFSET, NOW, TODAY, the RAND family) follow the recalculation
policy specified in [docs/formula-language.md](docs/formula-language.md)
section 4.1, with an injectable clock and random source. Errors are values
(`#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`, `#N/A`, `#NULL!`,
`#CYCLE!`, `#SPILL!`, `#CALC!`), never thrown exceptions. Workbooks
round-trip through XLSX: `workbookFromXlsx` reads and `workbookToXlsx`
writes, including formulas, number formats, tables, merged cells,
freeze panes, and custom column widths and row heights.

## Documentation

| Document                                             | Subject                                  |
| ---------------------------------------------------- | ---------------------------------------- |
| [docs/api.md](docs/api.md)                           | Public API reference                     |
| [docs/formula-language.md](docs/formula-language.md) | Grammar, references, operators, coercion |
| [docs/dynamic-arrays.md](docs/dynamic-arrays.md)     | Spilling, obstruction, broadcasting      |
| [docs/lambda.md](docs/lambda.md)                     | LET, LAMBDA, higher-order functions      |
| [docs/functions.md](docs/functions.md)               | Function catalog by category             |
| [docs/tables.md](docs/tables.md)                     | Excel Tables and structured references   |
| [docs/xlsx.md](docs/xlsx.md)                         | XLSX reader and writer                   |
| [docs/performance.md](docs/performance.md)           | Benchmark workloads and guarantees       |

Runnable examples are in [examples/](examples/); each example is a
standalone program that prints its results, and the test suite executes
every example and asserts its output.

## Performance

Benchmark workloads, reproduction commands, and algorithmic guarantees
are specified in [docs/performance.md](docs/performance.md).

## License

Apache-2.0. See [LICENSE](LICENSE). Attribution requirements are stated
in [NOTICE](NOTICE).

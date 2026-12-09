# calcforge

TypeScript spreadsheet formula engine: typed workbook API, dependency-graph
recalculation, Excel-compatible function library. Single runtime
dependency: fflate (ZIP/inflate for the XLSX reader).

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
references, array constants, dynamic arrays with spilling and the
spill-range operator (`A1#`), and the function library listed in
[docs/api.md](docs/api.md). Errors are values (`#DIV/0!`, `#VALUE!`,
`#REF!`, `#NAME?`, `#NUM!`, `#N/A`, `#NULL!`, `#CYCLE!`, `#SPILL!`,
`#CALC!`), never thrown exceptions.

## API reference

The full API reference, including the function coverage matrix, is
[docs/api.md](docs/api.md). Runnable examples are in
[examples/](examples/); each example asserts its expected output and runs
in the test suite.

## Performance

Measured performance claims and reproduction instructions are in
[docs/performance.md](docs/performance.md).

## License

Apache-2.0. See [LICENSE](LICENSE). Attribution requirements are stated
in [NOTICE](NOTICE).

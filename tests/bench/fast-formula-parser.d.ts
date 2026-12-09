/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
declare module "fast-formula-parser" {
  interface FormulaParserOptions {
    onVariable?: (name: string) => unknown;
    onRange?: (range: unknown) => unknown[];
  }
  export default class FormulaParser {
    constructor(options?: FormulaParserOptions);
    parse(formula: string): unknown;
  }
}

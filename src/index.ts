/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
export {
  cellAddress,
  col,
  colToLetters,
  coordOf,
  coordToA1,
  lettersToCol,
  parseA1,
  parseR1C1,
  type ParsedA1,
  row,
  type CellAddress,
  type CellCoord,
  type ColIndex,
  type RangeCoord,
  type RowIndex,
} from "./parser/address.js";
export type { BinaryOp, Node, Precedents } from "./parser/ast.js";
export { collectPrecedents } from "./parser/ast.js";
export {
  compareValues,
  numberToText,
  parseNumberText,
  scalarize,
  toBoolean,
  toNumber,
  toText,
} from "./engine/coercion.js";
export {
  dateToSerial,
  parseDateText,
  parseTimeText,
  serialToDate,
  serialToHms,
  serialToYmd,
  ymdToSerial,
  type Hms,
  type Ymd,
} from "./engine/dates.js";
export { Evaluator, type WorkbookReader } from "./engine/evaluator.js";
export {
  defineFunction,
  defineLazyFunction,
  FunctionRegistry,
  type ArgKind,
  type ArgValue,
  type ArgValues,
  type EvalContext,
  type FunctionDef,
  type Impl,
  type SpecBase,
} from "./functions/registry.js";
export { parseFormula, FormulaParseError, type ParseOptions } from "./parser/parser.js";
export { Interner, sharedInterner } from "./parser/interner.js";
export {
  assertNever,
  bool,
  CYCLE_ERR,
  DIV0,
  EMPTY,
  err,
  isRange,
  NA_ERR,
  NAME_ERR,
  num,
  NUM_ERR,
  NULL_ERR,
  rangeAt,
  REF_ERR,
  str,
  toCellValue,
  VALUE_ERR,
  type CellInput,
  type CellValue,
  type ErrorCode,
  type EvalValue,
  type RangeValue,
} from "./engine/types.js";
export {
  defaultRegistry,
  Sheet,
  Workbook,
  WorkbookBuilder,
  type WorkbookOptions,
} from "./engine/workbook.js";
export { readXlsx, workbookFromXlsx, type XlsxCell, type XlsxWorkbookData } from "./xlsx/xlsx.js";
export { inflate, unzip, type ZipEntry } from "./xlsx/zip.js";

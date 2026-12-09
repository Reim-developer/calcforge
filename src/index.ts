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
} from "@/parser/address";
export type { BinaryOp, Node, Precedents, StructuredSpecifier } from "@/parser/ast";
export { collectPrecedents } from "@/parser/ast";
export {
  compareValues,
  numberToText,
  parseNumberText,
  scalarize,
  toBoolean,
  toNumber,
  toText,
} from "@/engine/coercion";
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
} from "@/engine/dates";
export { Evaluator, type WorkbookReader } from "@/engine/evaluator";
export {
  defineArrayFunction,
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
} from "@/functions/registry";
export { parseFormula, FormulaParseError, type ParseOptions } from "@/parser/parser";
export { Interner, sharedInterner } from "@/parser/interner";
export {
  assertNever,
  bool,
  CALC_ERR,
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
  SPILL_ERR,
  str,
  toCellValue,
  VALUE_ERR,
  type CellInput,
  type CellValue,
  type ErrorCode,
  type EvalValue,
  type RangeValue,
} from "@/engine/types";
export {
  defaultRegistry,
  Sheet,
  Workbook,
  WorkbookBuilder,
  type WorkbookOptions,
} from "@/engine/workbook";
export {
  isValidTableName,
  TOTALS_FUNCTIONS,
  type AddTableOptions,
  type TableColumn,
  type TableInfo,
  type TotalsFunction,
} from "@/engine/tables";
export {
  readXlsx,
  workbookFromXlsx,
  type XlsxCell,
  type XlsxTable,
  type XlsxWorkbookData,
} from "@/xlsx/xlsx";
export { inflate, unzip, ZipError, type ZipEntry } from "@/xlsx/zip";
export { workbookToXlsx } from "@/xlsx/write";
export type { SheetSnapshot, SnapshotCell, WorkbookSnapshot } from "@/engine/workbook";

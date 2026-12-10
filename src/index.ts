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
export type { BinaryOp, Node, Precedents, StructuredSpecifier, UnaryOp } from "@/parser/ast";
export { collectPrecedents } from "@/parser/ast";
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
export { Evaluator, MAX_LAMBDA_DEPTH, type WorkbookReader } from "@/engine/evaluator";
export { isLambda, type LambdaValue } from "@/engine/environment";
export type { LambdaParam } from "@/parser/ast";
export type { ResolvedRef } from "@/engine/reference-resolver";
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
export {
  bool,
  CALC_ERR,
  CYCLE_ERR,
  DIV0,
  EMPTY,
  err,
  ERROR_CODES,
  isErrorCode,
  isRange,
  NA_ERR,
  NAME_ERR,
  num,
  NUM_ERR,
  NULL_ERR,
  REF_ERR,
  SPILL_ERR,
  str,
  VALUE_ERR,
  type CellInput,
  type CellValue,
  type ErrorCode,
  type EvalValue,
  type RangeArea,
  type RangeValue,
} from "@/engine/types";
export {
  defaultRegistry,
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
  type XlsxSheetLayout,
  type XlsxTable,
  type XlsxWorkbookData,
} from "@/xlsx/xlsx";
export { MAX_ZIP_ENTRIES, MAX_ZIP_ENTRY_BYTES, MAX_ZIP_TOTAL_BYTES, ZipError } from "@/xlsx/zip";
export { workbookToXlsx } from "@/xlsx/write";
export { Sheet } from "@/engine/sheet";
export type { SheetSnapshot, SnapshotCell, WorkbookSnapshot } from "@/engine/workbook";

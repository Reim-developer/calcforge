/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Built-in Excel number formats (ECMA-376 table). The reader maps
 * style indexes to format codes through this table; the writer maps
 * codes back to built-in ids where one exists and allocates custom
 * ids (164 and above) otherwise.
 */

export const BUILTIN_FORMATS: ReadonlyMap<number, string> = new Map([
  [0, "General"],
  [1, "0"],
  [2, "0.00"],
  [3, "#,##0"],
  [4, "#,##0.00"],
  [9, "0%"],
  [10, "0.00%"],
  [11, "0.00E+00"],
  [12, "# ?/?"],
  [13, "# ??/??"],
  [14, "mm-dd-yy"],
  [15, "d-mmm-yy"],
  [16, "d-mmm"],
  [17, "mmm-yy"],
  [18, "h:mm AM/PM"],
  [19, "h:mm:ss AM/PM"],
  [20, "h:mm"],
  [21, "h:mm:ss"],
  [22, "m/d/yy h:mm"],
  [37, "#,##0 ;(#,##0)"],
  [38, "#,##0 ;[Red](#,##0)"],
  [39, "#,##0.00;(#,##0.00)"],
  [40, "#,##0.00;[Red](#,##0.00)"],
  [45, "mm:ss"],
  [46, "[h]:mm:ss"],
  [47, "mmss.0"],
  [48, "##0.0E+0"],
  [49, "@"],
]);

const CODE_TO_ID: ReadonlyMap<string, number> = new Map(
  [...BUILTIN_FORMATS].map(([id, code]) => [code, id]),
);

/** Built-in id for a format code, when the code is a built-in. */
export function builtinFormatId(code: string): number | undefined {
  return CODE_TO_ID.get(code);
}

/** Format code for a built-in id. */
export function builtinFormatCode(id: number): string | undefined {
  return BUILTIN_FORMATS.get(id);
}

/** First id available for custom formats. */
export const FIRST_CUSTOM_FORMAT_ID = 164;

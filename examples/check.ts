/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */

/** Assertion helper for examples: throws on mismatch. */
export function check(actual: unknown, expected: unknown, label: string): void {
  const a = JSON.stringify(actual);
  const e = JSON.stringify(expected);
  if (a !== e) {
    throw new Error(`example check failed (${label}): expected ${e}, got ${a}`);
  }
}

/** Print example output when the file is executed directly. */
export function printWhenMain(lines: readonly string[], moduleUrl: string): void {
  const entry = process.argv[1] ?? "";
  if (entry !== "" && moduleUrl.endsWith(entry.split("/").pop() ?? "")) {
    console.log(lines.join("\n"));
  }
}

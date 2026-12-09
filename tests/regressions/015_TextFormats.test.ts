/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 015: TEXT number-format codes.
 *
 * The previous formatter handled only yyyy/yy/mm/dd/hh/ss by string
 * replacement: month names (mmmm) produced garbage, fraction
 * formats (?/?) were not rendered, time-only formats fell through
 * to the numeric path, and ? placeholders were not honored. Each
 * case below fails against that implementation.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

function text(formula: string): unknown {
  const wb = new Workbook();
  const s = wb.sheet("Sheet1");
  s.setFormula("A1", formula);
  const v = s.getValue("A1");
  return v.kind === "string" ? v.value : v;
}

describe("regression 015: TEXT formats", () => {
  it("month and weekday names", () => {
    expect(text('=TEXT(DATE(2026,1,15),"mmmm")')).toBe("January");
    expect(text('=TEXT(DATE(2026,1,15),"mmm dd, yyyy")')).toBe("Jan 15, 2026");
    // 2026-01-15 is a Thursday.
    expect(text('=TEXT(DATE(2026,1,15),"dddd")')).toBe("Thursday");
    expect(text('=TEXT(DATE(2026,1,15),"ddd")')).toBe("Thu");
  });

  it("minutes versus month, AM/PM, and elapsed time", () => {
    expect(text('=TEXT(TIME(13,5,9),"hh:mm:ss")')).toBe("13:05:09");
    expect(text('=TEXT(TIME(13,5,9),"h:mm AM/PM")')).toBe("1:05 PM");
    expect(text('=TEXT(DATE(2026,1,15)+TIME(13,5,9),"yyyy-mm-dd hh:mm")')).toBe(
      "2026-01-15 13:05",
    );
    expect(text('=TEXT(1.5,"[h]:mm")')).toBe("36:00");
  });

  it("fraction formats", () => {
    expect(text('=TEXT(0.5,"?/?")')).toBe("1/2");
    expect(text('=TEXT(1.25,"# ?/?")')).toBe("1 1/4");
    expect(text('=TEXT(0.3333,"?/??")')).toBe(" 1/ 3");
    expect(text('=TEXT(2,"# ?/?")')).toBe("2");
  });

  it("digit placeholders and quoted literals", () => {
    expect(text('=TEXT(5,"000")')).toBe("005");
    expect(text('=TEXT(1.5,"0.0?")')).toBe("1.5 ");
    expect(text('=TEXT(1234.5,"#,##0.00")')).toBe("1,234.50");
    expect(text('=TEXT(42,"""Total: ""0")')).toBe("Total: 42");
    expect(text('=TEXT(-3,"0;[Red]-0")')).toBe("-3");
  });
});

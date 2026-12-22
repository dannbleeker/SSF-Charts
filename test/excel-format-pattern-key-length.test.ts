import { describe, expect, it } from "vitest";
import { _patternsComputedForTest, formatPattern } from "../src/excel/serial-dates";

/**
 * The pattern cache is capped by count, not by key size: 1500 distinct 200 KB codes pinned ~300M
 * characters. Excel limits a number format to 255 characters, so a longer code is no format: it reads as
 * General and is never taken apart (`excel-format-over-limit-is-general.test.ts`), while a real-length
 * code is remembered.
 */
describe("format pattern cache and key length", () => {
  it("a code longer than Excel's 255-character limit is General and is not taken apart", () => {
    const hostile = '0.00"' + "x".repeat(300) + '"';
    const before = _patternsComputedForTest();
    expect(formatPattern(hostile)).toBe("");
    expect(_patternsComputedForTest() - before).toBe(0);
  });

  it("a code at Excel's 255-character limit is still remembered", () => {
    const edge = '0.00"' + "x".repeat(255 - 6) + '"';
    expect(edge.length).toBe(255);
    const before = _patternsComputedForTest();
    formatPattern(edge);
    formatPattern(edge);
    expect(_patternsComputedForTest() - before).toBe(1);
  });
});

import { describe, expect, it } from "vitest";
import { _patternsComputedForTest, formatPattern } from "../src/excel/serial-dates";

/**
 * The pattern cache is capped by count, not by key size: 1500 distinct 200 KB codes pinned ~300M
 * characters. Excel limits a number format to 255 characters, so a longer code is computed each time
 * and never remembered, while a real-length code still is.
 */
describe("format pattern cache and key length", () => {
  it("a code longer than Excel's 255-character limit is not remembered", () => {
    const hostile = '0.00"' + "x".repeat(300) + '"';
    const before = _patternsComputedForTest();
    const first = formatPattern(hostile);
    formatPattern(hostile);
    expect(_patternsComputedForTest() - before).toBe(2);
    expect(formatPattern(hostile)).toBe(first);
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

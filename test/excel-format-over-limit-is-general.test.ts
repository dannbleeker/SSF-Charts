import { describe, expect, it } from "vitest";
import { cellText, isPercentFormat } from "../src/excel/cell-text";
import { _patternsComputedForTest, formatPattern, isDateFormat } from "../src/excel/serial-dates";

/**
 * A number format from a workbook is hostile input, and Excel itself caps one at 255 characters. A longer code is no
 * format anyone could have typed, so it reads as General WITHOUT being taken apart: at 32,767 characters the take-apart
 * cost ~1.4 ms a cell, minutes over a big table, because a code too long to be a cache key was recomputed per cell.
 */
const padded = (head: string) => head + " ".repeat(32767 - head.length);

describe("a number format over Excel's 255-character limit", () => {
  it("reads as General: not a date, not a percent, no pattern", () => {
    for (const head of ["yyyy-mm-dd", "0.00%", "[h]:mm:ss"]) {
      const code = padded(head);
      expect(code.length).toBe(32767);
      expect(formatPattern(code)).toBe("");
      expect(isDateFormat(code)).toBe(false);
      expect(isPercentFormat(code)).toBe(false);
    }
  });

  it("is never taken apart, however many cells carry it", () => {
    const code = padded("yyyy-mm-dd");
    const before = _patternsComputedForTest();
    for (let i = 0; i < 2000; i++) formatPattern(code);
    expect(_patternsComputedForTest() - before).toBe(0);
  });

  it("leaves a cell's value as a quantity (a number, not an ISO date or a percentage)", () => {
    const text = cellText(46027, padded("yyyy-mm-dd"), "46027", { label: false, date1904: false });
    expect(text).toBe("46027");
    expect(cellText(0.035, padded("0.0%"), "3.5%", { label: false, date1904: false })).toBe("0.035");
  });

  it("costs about what a real format costs per cell (a generous bound, not a measurement)", () => {
    const code = padded('"');
    const t = performance.now();
    for (let i = 0; i < 5000; i++) cellText(1.5, code, "1.5", { label: false, date1904: false });
    expect(performance.now() - t).toBeLessThan(2000);
  });

  it("a code at the limit is still read", () => {
    const edge = "yyyy-mm-dd" + " ".repeat(245);
    expect(edge.length).toBe(255);
    expect(isDateFormat(edge)).toBe(true);
  });
});

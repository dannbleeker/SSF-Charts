import { describe, expect, it } from "vitest";
import { cellText } from "../src/excel/cell-text";
import { _patternsComputedForTest, formatPattern, isDateFormat } from "../src/excel/serial-dates";

/**
 * A selection repeats a few number formats across hundreds of thousands of cells; each format is taken
 * apart once, not once per cell. Counted, not timed: the take-apart count is what a slow run would multiply.
 */
const LONG = '[$-409]"x"[Red]' + "[h]".repeat(30) + "\\_m".repeat(30) + '"abc"'.repeat(8) + "0.00%"; // 240 chars, inside Excel's 255 limit so it is cached

describe("number format patterns are remembered per distinct format", () => {
  it("20,000 cells in one long format take the format apart once", () => {
    const before = _patternsComputedForTest();
    for (let i = 0; i < 20_000; i++) cellText(i, LONG, String(i), { label: false, date1904: false });
    expect(_patternsComputedForTest() - before).toBe(1);
  });

  it("the answer is the same as taking it apart fresh, and a hostile all-distinct sheet stays correct", () => {
    const want = formatPattern(LONG);
    for (let i = 0; i < 5000; i++)
      expect(formatPattern(`0.${"0".repeat(i % 7)}"u${i}"yy`)).toBe(`0.${"0".repeat(i % 7)}yy`);
    expect(formatPattern(LONG)).toBe(want);
    expect(isDateFormat("yyyy-mm-dd")).toBe(true);
    expect(isDateFormat("0.00")).toBe(false);
  });

  it("General and non-strings are not worth remembering", () => {
    const before = _patternsComputedForTest();
    formatPattern("General");
    formatPattern(undefined);
    formatPattern(42);
    expect(_patternsComputedForTest() - before).toBe(0);
  });
});

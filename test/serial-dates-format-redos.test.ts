/** `formatPattern` strips `[...]` blocks from a number-format code; a code past Excel's 255 characters is not taken apart at all. */
import { describe, expect, it } from "vitest";
import { _patternsComputedForTest, formatPattern, isDateFormat } from "../src/excel/serial-dates";

describe("formatPattern bracket stripping", () => {
  it("does no work on a code longer than Excel allows, however many brackets it opens", () => {
    const before = _patternsComputedForTest();
    const attack = "[".repeat(100_000);
    expect(formatPattern(attack)).toBe("");
    expect(isDateFormat(attack)).toBe(false);
    expect(_patternsComputedForTest()).toBe(before);
    expect(formatPattern("[".repeat(255))).toBe("[".repeat(255));
  });

  it("strips closed blocks exactly as before", () => {
    expect(formatPattern("[Red]0.00")).toBe("0.00");
    expect(formatPattern("[$-409]d-mmm-yy")).toBe("d-mmm-yy");
    expect(formatPattern("[h]:mm")).toBe("h:mm");
    expect(formatPattern("[[x]y]")).toBe("y]");
    expect(formatPattern("a[b")).toBe("a[b");
    expect(formatPattern("[a][b]c[")).toBe("c[");
  });
});

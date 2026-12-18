/** `formatPattern` strips `[...]` blocks from a number-format code; it must do so in linear time. */
import { describe, expect, it } from "vitest";
import { formatPattern, isDateFormat } from "../src/excel/serial-dates";

describe("formatPattern bracket stripping", () => {
  it("is linear on a code made of many unclosed brackets", () => {
    const attack = "[".repeat(100_000);
    const t = performance.now();
    formatPattern(attack);
    isDateFormat(attack);
    expect(performance.now() - t).toBeLessThan(100);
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

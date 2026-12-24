// @vitest-environment jsdom
/**
 * The last-resort decimal check in `plainNumber` must be linear. Its regex once
 * had `\d+\.?\d*`, where a digit run can be split between the two quantifiers in
 * a quadratic number of ways: 20k digits and a bad character took ~1.8 s, and a
 * pasted cell is as long as the clipboard says.
 */
import { describe, expect, it } from "vitest";
import { sheetToData } from "../src/taskpane/sheet-model";
import { typedNumber } from "../src/taskpane/cell-number";

const cell = (s: string) =>
  sheetToData({
    cells: [
      ["", "c"],
      ["s", s],
    ],
  });

describe("decimal check on a long digit run", () => {
  it("rejects 50k digits and a bad character within 100 ms", () => {
    const attack = "1".repeat(50_000) + "x";
    const t = performance.now();
    cell(attack);
    typedNumber(attack);
    expect(performance.now() - t).toBeLessThan(100);
  });

  it("still reads ordinary decimal syntax", () => {
    const read = (s: string) => (cell(s) as { series: { values: (number | null)[] }[] }).series[0]?.values[0];
    for (const [s, n] of [
      ["12", 12],
      ["12.", 12],
      [".5", 0.5],
      ["-3.25", -3.25],
      ["+7", 7],
      ["1e3", 1000],
      ["2.5E-2", 0.025],
      ["  42  ", 42],
    ] as const)
      expect(read(s), s).toBe(n);
  });
});

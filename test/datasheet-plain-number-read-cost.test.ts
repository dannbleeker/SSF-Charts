import { describe, expect, it } from "vitest";
import { sheetToData } from "../src/taskpane/sheet-model";

/**
 * Every cell went through the whole number reader: Unicode digit folding, the dressing pattern, six
 * counts and the grouping tests, about 3 us a cell. A sheet at the caps (4096 x 256) is a million
 * cells, which is 3 s of reading one chart, and the pane reads it again after every edit it draws.
 * A cell that is nothing but ASCII digits with at most one minus and one dot has one reading and
 * now takes it directly; everything else still goes through the reader.
 */
const sheetOf = (rows: number, cols: number, cell: (r: number, c: number) => string) => ({
  cells: [
    ["", ...Array.from({ length: cols }, (_, c) => "c" + c)],
    ...Array.from({ length: rows }, (_, r) => ["s" + r, ...Array.from({ length: cols }, (_, c) => cell(r, c))]),
  ],
});

const ms = (f: () => unknown) => {
  const t = performance.now();
  f();
  return performance.now() - t;
};

describe("a plain number cell is read directly", () => {
  it("reads a plain cell much faster than one that needs the reader, on the same grid", () => {
    const plain = sheetOf(200, 500, (r, c) => String(((r * 7 + c * 3) % 50) + 0.5));
    // "1,234.5" is a number only the full reader can place, so it takes the long way.
    const grouped = sheetOf(200, 500, (r, c) => `1,${String(((r * 7 + c * 3) % 900) + 100)}.5`);
    sheetToData(plain);
    sheetToData(grouped);
    const fast = ms(() => sheetToData(plain));
    const slow = ms(() => sheetToData(grouped));
    expect(fast).toBeLessThan(slow / 2);
  });

  it("reads exactly what it always read", () => {
    const texts = [
      "12",
      "-3",
      "0.5",
      "-12.75",
      "007",
      "-0",
      "1234567.125",
      "1,234",
      "1.234,5",
      "(5)",
      "5%",
      "-5-",
      " 5",
    ];
    const { series } = sheetToData({
      cells: [
        ["", ...texts.map((_, i) => "c" + i)],
        ["s", ...texts],
      ],
    });
    expect(series[0].values).toEqual([12, -3, 0.5, -12.75, 7, -0, 1234567.125, 1234, null, -5, 5, null, 5]);
  });
});

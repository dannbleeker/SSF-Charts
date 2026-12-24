// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { sheetToData } from "../src/taskpane/sheet-model";
import { dataShape } from "../src/taskpane/sheet-history";

/**
 * Undo and redo compare the grid's shape before and after (to know whether the panel's ranges are stale). That was
 * two `sheetToData` calls, which parse every cell and run every formula: 5 s per undo on a 20,000-cell sheet of
 * chained formulas, to compare two counts. The counts come from the grid now, and must be the ones `sheetToData` gives.
 */
const asData = (cells: string[][]) => {
  const d = sheetToData({ cells });
  return `${d.categories.length}x${d.series.length}`;
};

describe("the shape undo compares", () => {
  it("is the one sheetToData reports, for blank rows, 100%= and X extent rows, and a ragged header", () => {
    const grids: string[][][] = [
      [
        ["", "a", "b"],
        ["S1", "1", "2"],
      ],
      [
        ["", "a", "b", "c"],
        ["S1", "1", "2", "3"],
        ["", "", "", ""],
        ["S2", "4"],
        ["100%=", "10", "10", "10"],
      ],
      [
        ["", "a"],
        ["X extent", "1"],
        ["S1", "=1+1"],
        ["", ""],
        ["", ""],
        ["S2", ""],
      ],
      [[""], ["S1"]],
      [["", "a", "b"]],
    ];
    for (const g of grids) expect(dataShape(g)).toBe(asData(g));
  });

  it("does not evaluate the sheet: 20,000 cells of chained formulas cost nothing", () => {
    const col = (c: number) => String.fromCharCode(65 + c);
    const cells: string[][] = [];
    for (let r = 0; r < 1000; r++) {
      const row: string[] = [];
      for (let c = 0; c < 21; c++)
        row.push(r === 0 ? (c ? "C" + c : "") : c === 0 ? "S" + r : r === 999 ? "1" : `=${col(c)}${r + 2}+1`);
      cells.push(row);
    }
    const t = performance.now();
    expect(dataShape(cells)).toBe("20x999");
    expect(performance.now() - t).toBeLessThan(200);
  });
});

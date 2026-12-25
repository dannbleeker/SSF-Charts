import { describe, expect, it } from "vitest";
import { shiftFormulas, transposeFormula } from "../src/taskpane/sheet-formula-shift";

// "1.E3" is a number (1000) as in Excel; its E3 is an exponent. + Row, + Column and Transpose read it as a cell and rewrote it.
describe("an exponent after a point is not a reference", () => {
  const grid = () => [
    ["", "A", "B"],
    ["S", "=1.E3+B2", "=2"],
  ];
  it("+ Column and + Row leave 1.E3 alone and still move B2", () => {
    const cells = grid();
    shiftFormulas(cells, { axis: "col", op: "insert", at: 1 });
    expect(cells[1][1]).toBe("=1.E3+C2");
    shiftFormulas(cells, { axis: "row", op: "insert", at: 1 });
    expect(cells[1][1]).toBe("=1.E3+C3");
  });
  it("Transpose leaves 1.E3 alone and still swaps B2", () => {
    expect(transposeFormula("=1.E3+B2")).toBe("=1.E3+B2");
    expect(transposeFormula("=1.E3+C2")).toBe("=1.E3+B3");
  });
});

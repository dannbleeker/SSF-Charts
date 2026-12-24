import { describe, expect, it } from "vitest";
import { evaluateFormula } from "../src/taskpane/sheet-formula";
import { sheetToData } from "../src/taskpane/sheet-model";

// B2 = 7 and B23 = 99, so a reader that glues "B2 3" into "B23" is told apart from one that refuses it.
const cells = (() => {
  const rows: string[][] = [["", "a"]];
  for (let r = 2; r <= 30; r++) rows.push(["s" + r, String(r === 23 ? 99 : r === 2 ? 7 : r === 3 ? 5 : 0)]);
  return rows;
})();

describe("whitespace in a formula separates tokens; it never glues them", () => {
  it("two numbers with no operator between them are invalid, not their digits joined", () => {
    expect(evaluateFormula(cells, "1 2")).toBeNull();
    expect(evaluateFormula(cells, "1\t2")).toBeNull();
  });
  it("a reference followed by a number is invalid, not a read of another cell", () => {
    expect(evaluateFormula(cells, "B2 3")).toBeNull();
    expect(evaluateFormula(cells, "B 2")).toBeNull();
  });
  it("two references, a group after a number, and a number after a group are invalid", () => {
    expect(evaluateFormula(cells, "B2 B3")).toBeNull();
    expect(evaluateFormula(cells, "2 (3)")).toBeNull();
    expect(evaluateFormula(cells, "(3) 2")).toBeNull();
    expect(evaluateFormula(cells, "10% 2")).toBeNull();
  });
  it("a cell holding such a formula is a gap in the chart data", () => {
    const d = sheetToData({
      cells: [
        ["", "a"],
        ["s", "=1 2"],
      ],
    });
    expect(d.series[0].values[0]).toBeNull();
  });
  it("whitespace around operators and inside argument lists stays fine", () => {
    expect(evaluateFormula(cells, " 1 + 2 ")).toBe(3);
    expect(evaluateFormula(cells, "B2 * 3")).toBe(21);
    expect(evaluateFormula(cells, "SUM( B2 , B3 )")).toBe(12);
    expect(evaluateFormula(cells, "SUM( B2 : B3 )")).toBe(12);
    expect(evaluateFormula(cells, "( 1 + 2 ) * 2")).toBe(6);
    expect(evaluateFormula(cells, "- B2")).toBe(-7);
    expect(evaluateFormula(cells, "10 %")).toBe(0.1);
  });
});

import { describe, expect, it } from "vitest";
import { evaluateFormula } from "../src/taskpane/sheet-formula";

// "5." is a number in Excel (=B2*5.), and was an unreadable token here.
const cells = [
  ["", "A", "B"],
  ["S1", "2", "4"],
];

describe("a number written with a trailing point", () => {
  it('reads "5." as 5', () => {
    expect(evaluateFormula(cells, "B2*5.")).toBe(10);
    expect(evaluateFormula(cells, "5.+1")).toBe(6);
    expect(evaluateFormula(cells, "5.e1")).toBe(50);
    expect(evaluateFormula(cells, ".5*B2")).toBe(1);
    expect(evaluateFormula(cells, "1.2.3")).toBeNull();
  });
});

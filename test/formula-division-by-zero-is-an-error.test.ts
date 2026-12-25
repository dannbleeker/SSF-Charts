import { describe, expect, it } from "vitest";
import { evaluateFormula } from "../src/taskpane/sheet-formula";

// A division by zero, or any step that overflows, is an error where it happens. It used to become Infinity and be refused
// only at the top of the formula, so an enclosing division (x / Infinity is 0) or MIN/MAX (which pick the other side) hid it.
const cells: string[][] = [
  ["", "a", "b", "c"],
  ["s", "10", "4", "0"],
];

describe("a division by zero or an overflow is an error inside a formula too", () => {
  it("the premise: the bare division is refused", () => {
    expect(evaluateFormula(cells, "B2/D2")).toBeNull();
  });
  it("a division by an expression that is zero does not become 0", () => {
    expect(evaluateFormula(cells, "B2/(C2/D2)")).toBeNull();
    expect(evaluateFormula(cells, "1/(1/0)")).toBeNull();
  });
  it("MIN, MAX, SUM and AVG over a division by zero are errors, not the other argument", () => {
    for (const f of ["MIN(5,1/0)", "MAX(5,-1/0)", "SUM(5,1/0)", "AVG(5,1/0)", "MIN(1/0,5)"])
      expect(evaluateFormula(cells, f), f).toBeNull();
  });
  it("an overflow is an error, in a product, a sum, a literal and a function", () => {
    for (const f of [
      "1e308*10",
      "MIN(5,1e308*10)",
      "1/(1e308*10)",
      "MIN(5,1e308+1e308)",
      "MIN(5,1e999)",
      "SUM(1e308,1e308)",
      "AVG(1e308,1e308)",
    ])
      expect(evaluateFormula(cells, f), f).toBeNull();
  });
  it("percent cannot overflow, and ordinary arithmetic is unchanged", () => {
    expect(evaluateFormula(cells, "B2/C2")).toBe(2.5);
    expect(evaluateFormula(cells, "MIN(5,B2/C2)")).toBe(2.5);
    expect(evaluateFormula(cells, "0/5")).toBe(0);
    expect(evaluateFormula(cells, "1e308*0.5")).toBe(5e307);
    expect(evaluateFormula(cells, "B2%*C2")).toBe(0.4);
  });
});

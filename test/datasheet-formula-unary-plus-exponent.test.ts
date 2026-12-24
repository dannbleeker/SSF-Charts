// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { evaluateFormula } from "../src/taskpane/sheet-formula";
import { transposeSheet } from "../src/taskpane/sheet-model";

// Excel accepts a unary plus and an exponent literal; both used to read as a blank cell.
describe("formulas Excel accepts", () => {
  const cells = [
    ["", "a", "b"],
    ["r", "2", "3.5"],
  ];
  it("unary plus: =+B2 is 2", () => expect(evaluateFormula(cells, "+B2")).toBe(2));
  it("unary plus after an operator: =B2*+C2 is 7", () => expect(evaluateFormula(cells, "B2*+C2")).toBe(7));
  it("unary plus on a literal and under a minus", () => {
    expect(evaluateFormula(cells, "+5")).toBe(5);
    expect(evaluateFormula(cells, "-+B2")).toBe(-2);
    expect(evaluateFormula(cells, "2++3")).toBe(5);
  });
  it("exponent literals: 1e1, 1E-3, 2.5e+2, 1.5E2", () => {
    expect(evaluateFormula(cells, "B2*1e1")).toBe(20);
    expect(evaluateFormula(cells, "1E-3")).toBe(0.001);
    expect(evaluateFormula(cells, "2.5e+2")).toBe(250);
    expect(evaluateFormula(cells, "1.5E2+1")).toBe(151);
  });
  it("an E that is not an exponent is still a reference", () => {
    const wide = [
      ["", "a", "b", "c", "d", "e"],
      ["r", "1", "1", "1", "1", "7"],
    ];
    expect(evaluateFormula(wide, "2*F2")).toBe(14);
    expect(evaluateFormula(wide, "2E1+F2")).toBe(27);
  });
  it("the reference rewriter leaves an exponent literal alone through a transpose", () => {
    const m = transposeSheet({
      cells: [
        ["", "a"],
        ["r", "=B2*1E5+2e3"],
      ],
    });
    expect(m.cells[1][1]).toBe("=B2*1E5+2e3");
  });
});

import { describe, expect, it } from "vitest";
import { evaluateFormula } from "../src/taskpane/sheet-formula";

const cells: string[][] = [
  ["", "a"],
  ["s", "4"],
  ["t", "6"],
];

describe("a formula must end with every parenthesis closed", () => {
  it("an unopened ')' is invalid (the premise)", () => {
    expect(evaluateFormula(cells, "1+2)")).toBeNull();
  });
  it("an unclosed '(' is invalid too, not read as the group it began", () => {
    expect(evaluateFormula(cells, "(1+2")).toBeNull();
    expect(evaluateFormula(cells, "2*(1+2")).toBeNull();
    expect(evaluateFormula(cells, "((1+2)")).toBeNull();
  });
  it("an unclosed function call is invalid", () => {
    expect(evaluateFormula(cells, "SUM(B2:B3")).toBeNull();
    expect(evaluateFormula(cells, "SUM(B2,B3")).toBeNull();
  });
  it("balanced formulas still evaluate", () => {
    expect(evaluateFormula(cells, "(1+2)")).toBe(3);
    expect(evaluateFormula(cells, "((1+2)*2)")).toBe(6);
    expect(evaluateFormula(cells, "SUM(B2:B3)")).toBe(10);
  });
});

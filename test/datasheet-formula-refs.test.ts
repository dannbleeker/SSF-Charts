import { describe, expect, it } from "vitest";
import { evaluateFormula } from "../src/taskpane/sheet-formula";
import { sheetToData, transposeSheet } from "../src/taskpane/sheet-model";

const cells = [
  ["", "2024", "2025", "2026"],
  ["Sales", "100", "120", "150"],
];

describe("absolute references", () => {
  it("$B$2, B$2 and $B2 read the cell they name", () => {
    expect(evaluateFormula(cells, "C2/B2*100")).toBeCloseTo(120);
    expect(evaluateFormula(cells, "C2/$B$2*100")).toBeCloseTo(120);
    expect(evaluateFormula(cells, "C2/B$2*100")).toBeCloseTo(120);
    expect(evaluateFormula(cells, "C2/$B2*100")).toBeCloseTo(120);
  });
  it("work inside ranges and function arguments", () => {
    expect(evaluateFormula(cells, "SUM($B$2:$D$2)")).toBe(370);
    expect(evaluateFormula(cells, "MAX($B2,C$2,3)")).toBe(120);
  });
  it("a reference past the address space is still refused", () => {
    expect(evaluateFormula(cells, "$ZZZ$9999")).toBeNull();
  });
  it("transposing keeps the markers on the row/column they were written on and keeps the numbers", () => {
    const sheet = { cells: [...cells, ["Idx", "=B2/$B$2*100", "=C2/$B2*100", "=D2/B$2*100"]] };
    const t = transposeSheet(sheet);
    expect(t.cells[1][2]).toBe("=B2/$B$2*100");
    expect(t.cells[2][2]).toBe("=B3/B$2*100"); // $B2 (column fixed) -> B$2 (row fixed)
    expect(t.cells[3][2]).toBe("=B4/$B2*100"); // B$2 -> $B2
    expect(transposeSheet(t).cells).toEqual(sheet.cells);
    const a = sheetToData(sheet).series[1].values;
    const b = sheetToData(t).series.map((s) => s.values[1]);
    expect(b).toEqual(a);
  });
});

describe("percent literals", () => {
  it("10% is 0.1 and binds tighter than *", () => {
    expect(evaluateFormula(cells, "B2*10%")).toBeCloseTo(10);
    expect(evaluateFormula(cells, "B2*(1+10%)")).toBeCloseTo(110);
    expect(evaluateFormula(cells, "50%")).toBeCloseTo(0.5);
    expect(evaluateFormula(cells, "-25%")).toBeCloseTo(-0.25);
    expect(evaluateFormula(cells, "(5+5)%")).toBeCloseTo(0.1);
    expect(evaluateFormula(cells, "B2%")).toBeCloseTo(1);
  });
  it("a stray percent sign alone is still unreadable", () => {
    expect(evaluateFormula(cells, "%")).toBeNull();
    expect(evaluateFormula(cells, "5%%")).toBeCloseTo(0.0005);
  });
});

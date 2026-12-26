import { expect, it } from "vitest";
import { transposeSheet } from "../src/taskpane/sheet-model";
import { sheetToData } from "../src/taskpane/sheet-model";

it("a reference to row 0 names no cell: a Transpose leaves it as typed", () => {
  const cells = [
    ["", "P", "Q"],
    ["S", "=A0+5", "3"],
    ["T", "=B0", "=C0"],
  ];
  const turned = transposeSheet({ cells });
  expect(turned.cells[1][1]).toBe("=A0+5");
  expect(turned.cells[1][2]).toBe("=B0");
  expect(sheetToData(turned).series.map((s) => s.values[0])).toEqual(sheetToData({ cells }).series[0].values);
});

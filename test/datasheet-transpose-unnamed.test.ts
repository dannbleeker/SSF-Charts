import { describe, expect, it } from "vitest";
import { dataToSheet, sheetToData, transposeSheet } from "../src/taskpane/sheet-model";
import type { ChartData } from "../src/core/types";

describe("transposing an unnamed, valueless series", () => {
  const data: ChartData = {
    categories: ["A", "B"],
    series: [
      { name: "Before", values: [1, 2] },
      { name: "", values: [null, null] },
      { name: "After", values: [3, 4] },
    ],
  };
  it("becomes an unnamed category, not one called two quote marks", () => {
    const back = sheetToData(transposeSheet(dataToSheet(data)));
    expect(back.categories).toEqual(["Before", "", "After"]);
  });
  it("the sheet text survives a second transpose", () => {
    const sheet = dataToSheet(data);
    expect(transposeSheet(transposeSheet(sheet)).cells).toEqual(sheet.cells);
  });
});

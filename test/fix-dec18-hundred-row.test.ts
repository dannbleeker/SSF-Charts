import { describe, expect, it } from "vitest";
import { dataToSheet, seriesNamesOf, sheetToData, type SheetModel } from "../src/taskpane/sheet-model";
import { seriesIndexOfRow } from "../src/taskpane/sheet-rows";
import type { ChartData } from "../src/core/types";

/**
 * Decision 2026-12-18 (BACKLOG, fourth bug hunt, item 4): the denominator row of a
 * 100% chart is spelled "100%=" and only that. A series that is called "100%" (or
 * "100 %") is a series.
 */
const cats = ["A", "B"];

const roundTrip = (data: ChartData): ChartData => sheetToData(dataToSheet(data));

describe("a series named 100% survives the pane round trip", () => {
  for (const name of ["100%", "100 %", "100%  "]) {
    it(`"${name}" stays a series and does not become the denominator row`, () => {
      const data: ChartData = {
        categories: cats,
        series: [
          { name: "Before", values: [1, 2] },
          { name, values: [3, 4] },
          { name: "After", values: [5, 6] },
        ],
      };
      const back = roundTrip(data);
      expect(back.series.map((s) => s.name)).toEqual(["Before", name.trim(), "After"]);
      expect(back.hundredPercent).toBeUndefined();
      expect(back.series[1].values).toEqual([3, 4]);
    });
  }

  it("the series-aware helpers count it as a series too", () => {
    const sheet: SheetModel = {
      cells: [
        ["", "A", "B"],
        ["100%", "3", "4"],
        ["Next", "5", "6"],
      ],
    };
    expect(seriesNamesOf(sheet)).toEqual(["100%", "Next"]);
    expect(seriesIndexOfRow(sheet.cells, 2)).toBe(1);
  });
});

describe("controls: the documented 100%= row still works", () => {
  it("the writer always writes the 100%= spelling", () => {
    const sheet = dataToSheet({ categories: cats, series: [{ name: "S", values: [1, 2] }], hundredPercent: [10, 20] });
    expect(sheet.cells[1][0]).toBe("100%=");
  });

  it("100%= (also spaced or any case) reads as the denominator and is not a series", () => {
    for (const label of ["100%=", "100 %=", "100% =", "100%="]) {
      const sheet: SheetModel = {
        cells: [
          ["", "A", "B"],
          [label, "10", "20"],
          ["S", "1", "2"],
        ],
      };
      const d = sheetToData(sheet);
      expect(d.hundredPercent).toEqual([10, 20]);
      expect(d.series.map((s) => s.name)).toEqual(["S"]);
      expect(seriesNamesOf(sheet)).toEqual(["S"]);
    }
  });

  it("round trips a hundredPercent row", () => {
    const back = roundTrip({ categories: cats, series: [{ name: "S", values: [1, 2] }], hundredPercent: [10, 20] });
    expect(back.hundredPercent).toEqual([10, 20]);
    expect(back.series).toHaveLength(1);
  });
});

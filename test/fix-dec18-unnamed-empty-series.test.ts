import { describe, expect, it } from "vitest";
import { dataToSheet, seriesNamesOf, sheetToData, type SheetModel } from "../src/taskpane/sheet-model";
import { seriesIndexOfRow } from "../src/taskpane/sheet-rows";
import type { ChartData } from "../src/core/types";

/**
 * Decision 2026-12-18 (BACKLOG, fourth bug hunt, item 5): a series with no name and
 * no values in range used to be written as a fully blank row, which is what the
 * sheet means by a stack separator, so it read back as a separator and the series
 * was gone. It is now written with the name cell `""`, which reads back as an
 * unnamed series; a truly blank row is still the separator.
 */
const cats = ["A", "B"];
const roundTrip = (data: ChartData): ChartData => sheetToData(dataToSheet(data));

describe("an unnamed series with no values survives the pane round trip", () => {
  for (const values of [[], [null, null], [undefined as unknown as null]]) {
    it(`values ${JSON.stringify(values)} stay a series between two others`, () => {
      const back = roundTrip({
        categories: cats,
        series: [
          { name: "Before", values: [1, 2] },
          { name: "", values },
          { name: "After", values: [3, 4] },
        ],
      });
      expect(back.series.map((s) => s.name)).toEqual(["Before", "", "After"]);
      // It is a series, not a stack split: nothing gained a stack number.
      expect(back.series.every((s) => s.stack == null)).toBe(true);
    });
  }

  it("a series with no name key at all behaves the same", () => {
    const back = roundTrip({
      categories: cats,
      series: [{ values: [1, 2] }, { values: [] }, { values: [3, 4] }] as unknown as ChartData["series"],
    });
    expect(back.series).toHaveLength(3);
  });

  it("the series-aware helpers count it, with an empty name", () => {
    const sheet = dataToSheet({
      categories: cats,
      series: [
        { name: "Before", values: [1, 2] },
        { name: "", values: [] },
        { name: "After", values: [3, 4] },
      ],
    });
    expect(seriesNamesOf(sheet)).toEqual(["Before", "", "After"]);
    expect(seriesIndexOfRow(sheet.cells, 3)).toBe(2);
  });

  it("an unnamed series WITH values is still written with a blank name cell", () => {
    const sheet = dataToSheet({ categories: cats, series: [{ name: "", values: [1, 2] }] });
    expect(sheet.cells[1]).toEqual(["", "1", "2"]);
  });
});

describe("controls: a blank row is still the stack separator", () => {
  it("a typed blank row splits two stacks", () => {
    const sheet: SheetModel = {
      cells: [
        ["", "A", "B"],
        ["P", "1", "2"],
        ["", "", ""],
        ["Q", "3", "4"],
      ],
    };
    const d = sheetToData(sheet);
    expect(d.series.map((s) => [s.name, s.stack])).toEqual([
      ["P", 0],
      ["Q", 1],
    ]);
  });

  it("a stack boundary still round trips through a blank separator row", () => {
    const data: ChartData = {
      categories: cats,
      series: [
        { name: "P", values: [1, 2], stack: 0 },
        { name: "Q", values: [3, 4], stack: 1 },
      ],
    };
    const sheet = dataToSheet(data);
    expect(sheet.cells[2].every((c) => c === "")).toBe(true);
    expect(sheetToData(sheet).series.map((s) => s.stack)).toEqual([0, 1]);
  });

  it("an unnamed empty series next to a stack boundary keeps both", () => {
    const back = roundTrip({
      categories: cats,
      series: [
        { name: "P", values: [1, 2], stack: 0 },
        { name: "", values: [], stack: 0 },
        { name: "Q", values: [3, 4], stack: 1 },
      ],
    });
    expect(back.series.map((s) => [s.name, s.stack])).toEqual([
      ["P", 0],
      ["", 0],
      ["Q", 1],
    ]);
  });
});

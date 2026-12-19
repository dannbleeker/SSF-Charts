import { describe, expect, it } from "vitest";
import { cellText, trimBlankEdges } from "../src/excel/cell-text";
import { excelSerialToISO } from "../src/excel/serial-dates";
import { sheetToData } from "../src/taskpane/datasheet";

const build = (values: unknown[][], fmt: unknown[][], date1904 = false) =>
  sheetToData({
    cells: trimBlankEdges(
      values.map((row, r) =>
        row.map((v, c) => cellText(v, fmt[r]?.[c], undefined, { label: r === 0 || c === 0, date1904 })),
      ),
    ),
  });

describe("a serial before the first day is no day", () => {
  it("is no day on the 1900 system at 0 and below", () => {
    expect(excelSerialToISO(0)).toBe("");
    expect(excelSerialToISO(-5)).toBe("");
    expect(excelSerialToISO(-0.5)).toBe("");
    expect(excelSerialToISO(1)).toBe("1900-01-01");
    expect(excelSerialToISO(0.5)).not.toBe("");
  });
  it("is a day on the 1904 system at 0 and none below", () => {
    expect(excelSerialToISO(0, true)).toBe("1904-01-01");
    expect(excelSerialToISO(-1, true)).toBe("");
  });
  it("a 0 in a date column is a gap and leaves the chart on dates only if a date is there", () => {
    const fmt = [
      ["", "", ""],
      ["", "m/d/yyyy", "m/d/yyyy"],
    ];
    const d = build(
      [
        ["", "A", "B"],
        ["S", 0, 46027],
      ],
      fmt,
    );
    expect(d.series[0].values[0]).toBeNull();
    expect(d.series[0].values[1]).not.toBeNull();
    const none = build(
      [
        ["", "A", "B"],
        ["S", 0, 0],
      ],
      fmt,
    );
    expect(none.dates).toBeUndefined();
    expect(none.series[0].values).toEqual([null, null]);
  });
});

// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import { SHEET_ROWS, generate, installExcel, sheet, table } from "./helpers/excel-fake-sheet";

/**
 * A filtered table is mostly hidden rows, and the window that reaches a chart's worth of visible ones
 * is as long as the filter is selective. Each pass used to widen by the visible rows still missing, as
 * if every row in the way were visible, so a table with every 17th row showing gave 67 series of the
 * 256 it holds and the note blamed the chart's limits. The hidden rows are asked about first, which
 * says exactly how far to read.
 */
beforeAll(installExcel);

const filter = (rows: number, every: number) => {
  for (let r = 1; r <= rows; r++) if (r % every !== 0) sheet.hiddenRows.add(r);
};

describe("a filtered table fills the chart", () => {
  it("5000 rows with every 17th visible: 256 series, and the note names the chart's limit", async () => {
    sheet.reset();
    table(0, 0, 5000, 3);
    filter(5000, 17);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 5001, cols: 4 });
    expect(cfg?.data.series.length, note).toBe(256);
    expect(note).toContain("a chart holds at most");
    expect(note).not.toMatch(/stopped reading early/i);
    expect(sheet.served, "cells asked for").toBeLessThanOrEqual(256 * 17 * 4 + 100);
  });

  it("the same filter on whole columns A:D", async () => {
    sheet.reset();
    table(0, 0, 5000, 3);
    filter(5000, 17);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: SHEET_ROWS, cols: 4 });
    expect(cfg?.data.series.length, note).toBe(256);
  });

  it("30000 rows with 1% visible", async () => {
    sheet.reset();
    table(0, 0, 30000, 3);
    filter(30000, 100);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 30001, cols: 4 });
    expect(cfg?.data.series.length, note).toBe(256);
    expect(sheet.served).toBeLessThanOrEqual(30001 * 4);
  });

  it("1300 rows with 1100 hidden: all 200 visible series, not 180", async () => {
    sheet.reset();
    table(0, 0, 1300, 3);
    for (let r = 1; r <= 1100; r++) sheet.hiddenRows.add(r);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 1301, cols: 4 });
    expect(cfg?.data.series.length, note).toBe(200);
    expect(cfg?.data.series[0]).toMatchObject({ name: "S1101" });
  });

  it("filtered columns of a transposed table", async () => {
    sheet.reset();
    table(0, 0, 3, 5000);
    for (let c = 1; c <= 5000; c++) if (c % 2) sheet.hiddenCols.add(c);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 4, cols: 5001 });
    expect(cfg?.data.categories.length, note).toBe(2500);
  });
});

// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import { SHEET_COLS, SHEET_ROWS, generate, installExcel, key, sheet, table } from "./helpers/excel-fake-sheet";

/**
 * A first window with nothing in it says nothing about where the data starts, and widening used to
 * double BOTH axes every pass: a whole-sheet selection with one value in each far corner asked the
 * host for 22 million cells (55.8 million with the first column hidden), each as values, number
 * format and text, against the ~2.1 million a full chart's window is. The cells asked for are now
 * capped across the whole read, and a read the cap stops says so rather than blaming the chart.
 */
beforeAll(installExcel);

const CAP = 2 * 257 * 4097;

describe("a blank first window", () => {
  it("one value at XFD1 and one at A1048576: the cells asked for stay under the cap, and the stop is named", async () => {
    sheet.reset();
    sheet.cells.set(key(0, SHEET_COLS - 1), 5);
    sheet.cells.set(key(SHEET_ROWS - 1, 0), 7);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: SHEET_ROWS, cols: SHEET_COLS });
    expect(sheet.served, "cells asked for").toBeLessThanOrEqual(CAP);
    expect(cfg).toBeUndefined();
    expect(note).toMatch(/stopped reading early/i);
  });

  it("the same with the first of those columns hidden", async () => {
    sheet.reset();
    sheet.cells.set(key(0, SHEET_COLS - 1), 5);
    sheet.cells.set(key(SHEET_ROWS - 1, 0), 7);
    sheet.hiddenCols.add(SHEET_COLS - 1);
    const { note } = await generate({ r0: 0, c0: 0, rows: SHEET_ROWS, cols: SHEET_COLS });
    expect(sheet.served, "cells asked for").toBeLessThanOrEqual(CAP);
    expect(note).toMatch(/stopped reading early/i);
  });

  it("data below a blank window is still found when the window can grow to it", async () => {
    sheet.reset();
    table(699, 0, 5, 3);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 3000, cols: 4 });
    expect(cfg?.data.series.length, note).toBe(5);
    expect(note).not.toMatch(/stopped reading early/i);
    expect(sheet.served).toBeLessThanOrEqual(3000 * 4);
  });
});

describe("a window that cannot reach the chart's worth of data", () => {
  it("600 hidden rows ahead of a 1000-row table in a 4100-column selection: the cap stops it and the note says so", async () => {
    sheet.reset();
    table(0, 0, 1000, 3);
    for (let r = 1; r <= 600; r++) sheet.hiddenRows.add(r);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 1001, cols: 4100 });
    expect(sheet.served, "cells asked for").toBeLessThanOrEqual(CAP);
    expect(cfg?.data.series.length).toBeGreaterThan(0);
    expect(cfg?.data.series.length).toBeLessThan(256);
    expect(note).toMatch(/stopped reading early/i);
    expect(note).toMatch(/hidden/i);
    expect(note).toContain(`${cfg?.data.series.length} series`);
    expect(note).not.toContain("a chart holds at most");
  });
});

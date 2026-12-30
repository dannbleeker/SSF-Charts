// @vitest-environment jsdom
/** A hidden helper column reaching further down than the table is nothing left out: no "Read only the first" sentence. */
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, key, sheet, table } from "./helpers/excel-fake-sheet";

beforeAll(installExcel);

describe("rows past the window", () => {
  it("are not said to be unread when only a hidden column holds them", async () => {
    for (const sel of [{ r0: 0, c0: 0, rows: 900, cols: 6 }]) {
      sheet.reset();
      table(0, 0, 30, 3);
      for (let r = 1; r < 900; r++) sheet.cells.set(key(r, 5), r);
      sheet.hiddenCols.add(5);
      const out = await generate(sel);
      expect(out.cfg?.data.series).toHaveLength(30);
      expect(out.note).not.toMatch(/Read only the first|Stopped reading early/);
    }
  });
});

describe("rows past the window, of whole columns and of hidden rows", () => {
  it("are not said to be unread for a table that does not start in column A", async () => {
    sheet.reset();
    table(0, 1, 30, 3);
    for (let r = 1; r < 900; r++) sheet.cells.set(key(r, 6), r);
    sheet.hiddenCols.add(6);
    const out = await generate({ r0: 0, c0: 0, rows: 1_048_576, cols: 7 });
    expect(out.note).not.toMatch(/Read only the first|Stopped reading early/);
  });

  it("are not said to be unread when every row past the window is hidden", async () => {
    sheet.reset();
    table(0, 0, 256, 3);
    for (let r = 257; r < 400; r++) {
      sheet.cells.set(key(r, 1), r);
      sheet.hiddenRows.add(r);
    }
    const out = await generate({ r0: 0, c0: 0, rows: 900, cols: 4 });
    expect(out.note).not.toMatch(/Read only the first|Stopped reading early/);
  });
});

describe("hidden rows past the window", () => {
  it("are in the count of rows left out", async () => {
    sheet.reset();
    table(0, 0, 257, 3);
    sheet.hiddenRows.add(5);
    for (let r = 258; r < 400; r++) {
      sheet.cells.set(key(r, 1), r);
      sheet.hiddenRows.add(r);
    }
    const out = await generate({ r0: 0, c0: 0, rows: 900, cols: 4 });
    expect(out.note).toMatch(/143 hidden/);
  });
});

describe("the excel fake's counts", () => {
  it("are there only once loaded", async () => {
    const g = globalThis as any;
    await g.Excel.run(async (ctx: any) => {
      const range = ctx.workbook.getSelectedRange();
      expect(() => range.rowCount).toThrow("PropertyNotLoaded");
      expect(() => range.columnCount).toThrow("PropertyNotLoaded");
    });
  });
});

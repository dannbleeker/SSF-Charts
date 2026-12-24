// @vitest-environment jsdom
/**
 * A table whose series names sit in column C, with A and B empty: A:D-style whole columns read one series
 * and one category fewer than the rectangle over the same cells, because the blank lead column was
 * subtracted from the budget although the padding is dropped again before the chart is built.
 */
import { beforeAll, describe, expect, it } from "vitest";
import { SHEET_ROWS, generate, installExcel, sheet, table } from "./helpers/excel-fake-sheet";

beforeAll(installExcel);

describe("whole columns over a table that starts right of column A, at the limits", () => {
  it("reads 256 series like the rectangle (transposed)", async () => {
    sheet.reset();
    table(0, 2, 3, 300);
    const rect = await generate({ r0: 0, c0: 0, rows: 4, cols: 303 }, true);
    const cols = await generate({ r0: 0, c0: 0, rows: SHEET_ROWS, cols: 303 }, true);
    expect(rect.cfg?.data.series.length, "set-up: the rectangle is cut at the limit").toBe(256);
    expect(cols.cfg?.data.series.length).toBe(256);
    expect(cols.cfg?.data).toEqual(rect.cfg?.data);
  });

  it("reads 4096 categories like the rectangle", async () => {
    sheet.reset();
    table(0, 2, 3, 4100);
    const rect = await generate({ r0: 0, c0: 0, rows: 4, cols: 4103 });
    const cols = await generate({ r0: 0, c0: 0, rows: SHEET_ROWS, cols: 4103 });
    expect(rect.cfg?.data.categories.length, "set-up: the rectangle is cut at the limit").toBe(4096);
    expect(cols.cfg?.data.categories.length).toBe(4096);
    expect(cols.cfg?.data).toEqual(rect.cfg?.data);
  });
});

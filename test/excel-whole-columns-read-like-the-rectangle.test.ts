// @vitest-environment jsdom
/**
 * Header C0,C1,C2 in B1:D1, numbers in B2:D4, column A empty. A1:D4 read three series, "Series 1" to "Series 3", with every value;
 * A:D (the same cells, by their column headers) took the first data column as the series names and said nothing, because the used
 * range starts at B and the blank column A the rectangle keeps was gone. Whole columns read as the rectangle over the same cells.
 */
import { beforeAll, describe, expect, it } from "vitest";
import { SHEET_ROWS, generate, installExcel, key, sheet, table } from "./helpers/excel-fake-sheet";

beforeAll(installExcel);

function headedNumbers() {
  sheet.reset();
  for (let c = 0; c < 3; c++) sheet.cells.set(key(0, 1 + c), `C${c}`);
  for (let r = 1; r <= 3; r++) for (let c = 0; c < 3; c++) sheet.cells.set(key(r, 1 + c), r * 10 + c);
}
const whole = (c0: number, cols: number) => ({ r0: 0, c0, rows: SHEET_ROWS, cols });

describe("whole columns against the rectangle over the same cells", () => {
  it("reads the unnamed table of B1:D4 the same for A:D as for A1:D4", async () => {
    headedNumbers();
    const rect = await generate({ r0: 0, c0: 0, rows: 4, cols: 4 });
    const cols = await generate(whole(0, 4));
    expect(rect.cfg?.data.series.map((s) => (s as { name: string }).name)).toEqual([
      "Series 1",
      "Series 2",
      "Series 3",
    ]);
    expect(cols.cfg?.data).toEqual(rect.cfg?.data);
  });

  it("reads a table whose names are in B the same for A:D as for A1:D4", async () => {
    sheet.reset();
    table(0, 1, 3, 4);
    const rect = await generate({ r0: 0, c0: 0, rows: 4, cols: 6 });
    const cols = await generate(whole(0, 6));
    expect(rect.cfg?.data.series.map((s) => (s as { name: string }).name)).toEqual(["S1", "S2", "S3"]);
    expect(cols.cfg?.data).toEqual(rect.cfg?.data);
  });

  it("does not invent a blank column for a hidden one before the data", async () => {
    headedNumbers();
    sheet.hiddenCols.add(0);
    const rect = await generate({ r0: 0, c0: 0, rows: 4, cols: 4 });
    const cols = await generate(whole(0, 4));
    expect(cols.cfg?.data).toEqual(rect.cfg?.data);
  });

  it("property: every placement of a small table reads alike as whole columns and as a rectangle", async () => {
    for (const left of [0, 1, 2, 3]) {
      for (const named of [true, false]) {
        for (const lead of [0, 1, 2]) {
          sheet.reset();
          if (named) table(0, left + lead, 2, 3);
          else {
            for (let c = 0; c < 3; c++) sheet.cells.set(key(0, left + lead + c), `C${c}`);
            for (let r = 1; r <= 2; r++) for (let c = 0; c < 3; c++) sheet.cells.set(key(r, left + lead + c), r + c);
          }
          const cols = left + lead + 5;
          const rect = await generate({ r0: 0, c0: 0, rows: 3, cols });
          const all = await generate(whole(0, cols));
          expect(all.cfg?.data, `left ${left}, lead ${lead}, named ${named}`).toEqual(rect.cfg?.data);
        }
      }
    }
  });

  /** Header C0.. from B, rows of numbers under it, column A blank: the blank column counts toward what a chart holds. */
  function wideHeaded(cols: number) {
    sheet.reset();
    for (let c = 0; c < cols; c++) sheet.cells.set(key(0, 1 + c), `C${c}`);
    for (let r = 1; r <= 2; r++) for (let c = 0; c < cols; c++) sheet.cells.set(key(r, 1 + c), r * 10 + (c % 7));
  }

  it("at the 4,096-category limit gives the block's categories, not one more for the blank column", async () => {
    wideHeaded(4100);
    const rect = await generate({ r0: 0, c0: 0, rows: 3, cols: 4102 });
    const cols = await generate(whole(0, 4102));
    expect(rect.cfg?.data.categories.length, "set-up: the block is cut at the limit").toBe(4096);
    expect(cols.cfg?.data.categories.length).toBe(4096);
    expect(cols.cfg?.data).toEqual(rect.cfg?.data);
  }, 60000);

  it("at the 256-series limit, transposed, gives the block's series, not one more", async () => {
    wideHeaded(300);
    const rect = await generate({ r0: 0, c0: 0, rows: 3, cols: 302 }, true);
    const cols = await generate(whole(0, 302), true);
    expect(rect.cfg?.data.series.length, "set-up: the block is cut at the limit").toBe(256);
    expect(cols.cfg?.data.series.length).toBe(256);
    expect(cols.cfg?.data).toEqual(rect.cfg?.data);
  });
});

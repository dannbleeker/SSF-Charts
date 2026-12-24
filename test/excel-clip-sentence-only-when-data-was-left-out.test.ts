// @vitest-environment jsdom
/**
 * "Read only the first 257 of 900 rows ... a chart holds at most 256 series" was said for a 900-row selection whose table ended at row 31:
 * everything was read, and the rest of the selection is blank. It is said when the selection holds data past what was read.
 */
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, key, sheet, table } from "./helpers/excel-fake-sheet";

beforeAll(installExcel);

describe("the sentence about rows that were not read", () => {
  it("is not said for a table read completely inside a longer selection", async () => {
    for (const top of [0, 100]) {
      sheet.reset();
      table(top, 0, 30, 3);
      const out = await generate({ r0: 0, c0: 0, rows: 900, cols: 4 });
      expect(out.cfg?.data.series, `top ${top}`).toHaveLength(30);
      expect(out.note, `top ${top}`).not.toMatch(/Read only the first/);
    }
  });

  it("is said when a table runs past what a chart holds", async () => {
    sheet.reset();
    table(0, 0, 348, 3);
    const out = await generate({ r0: 0, c0: 0, rows: 900, cols: 4 });
    expect(out.note).toMatch(/Read only the first 257 of 900 rows/);
  });

  it("names only the axis that was cut", async () => {
    sheet.reset();
    table(0, 0, 348, 3);
    const rowsCut = await generate({ r0: 0, c0: 0, rows: 900, cols: 4 });
    expect(rowsCut.note).toMatch(/Read only the first 257 of 900 rows /);
    expect(rowsCut.note).not.toMatch(/columns/);
    sheet.reset();
    table(0, 0, 3, 4200);
    const colsCut = await generate({ r0: 0, c0: 0, rows: 4, cols: 4300 });
    expect(colsCut.note).toMatch(/Read only the first \d+ of 4300 columns /);
    expect(colsCut.note).not.toMatch(/ rows /);
  });

  it("is said when a value lies far below the table, past the window", async () => {
    sheet.reset();
    table(0, 0, 30, 3);
    sheet.cells.set(key(800, 0), "stray");
    const out = await generate({ r0: 0, c0: 0, rows: 900, cols: 4 });
    expect(out.note).toMatch(/Read only the first|Stopped reading early/);
  });
});

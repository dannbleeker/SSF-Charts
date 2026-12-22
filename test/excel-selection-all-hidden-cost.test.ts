// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, key, sheet, table } from "./helpers/excel-fake-sheet";

/**
 * A selection that is hidden from end to end says so without reading it. The hidden-ness is asked
 * first, and once that shows not one visible row (or column) the cells have nothing to add: they were
 * read all the same, 300,000 of them for 100,000 hidden rows of three columns (the read before the
 * window was sized by hidden-ness asked for about 24,000).
 */
beforeAll(installExcel);

describe("a selection with nothing visible", () => {
  it("100000 hidden rows x 3 columns: says everything is hidden and asks for no cells", async () => {
    sheet.reset();
    for (let r = 0; r < 100000; r++) {
      sheet.cells.set(key(r, 0), "N" + r);
      sheet.cells.set(key(r, 1), r);
      sheet.cells.set(key(r, 2), r);
      sheet.hiddenRows.add(r);
    }
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 100000, cols: 3 });
    expect(cfg).toBeUndefined();
    expect(note).toMatch(/hidden or filtered out, so there is nothing to chart/);
    expect(sheet.served, "cells asked for").toBe(0);
  }, 60000);

  it("every column hidden: the same, however many rows there are", async () => {
    sheet.reset();
    table(0, 0, 3000, 3);
    for (let c = 0; c < 4; c++) sheet.hiddenCols.add(c);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 3001, cols: 4 });
    expect(cfg).toBeUndefined();
    expect(note).toMatch(/nothing to chart/);
    expect(sheet.served, "cells asked for").toBe(0);
  });

  it("one visible row at the very end, under the header, is still found and charted", async () => {
    sheet.reset();
    table(0, 0, 20000, 3);
    for (let r = 1; r < 20000; r++) sheet.hiddenRows.add(r);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 20001, cols: 4 });
    expect(cfg?.data.series.length, note).toBe(1);
    expect(cfg?.data.series[0]).toMatchObject({ name: "S20000" });
  }, 60000);
});

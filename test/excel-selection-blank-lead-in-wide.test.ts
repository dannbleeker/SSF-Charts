// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, sheet, table } from "./helpers/excel-fake-sheet";

/**
 * A wide selection whose data starts below or right of a blank lead-in keeps the series it holds.
 * The first window of such a selection is blank, widening it doubled both axes in proportion, and the
 * cap on the cells asked for stopped it short of data that was a few hundred rows away: 142 series
 * of 256, where reading it all gave 256. The data's own box (the used range of the selection) says
 * where it starts and ends, so the window grows toward it, and what lies outside the box is blank by
 * definition and is not asked of the host.
 */
beforeAll(installExcel);

const CAP = 2 * 257 * 4097;

describe("a blank lead-in in a wide selection", () => {
  it("2000 x 5000 with a 1000 x 9 table at row 300: 256 series, read within the cap, not stopped", async () => {
    sheet.reset();
    table(300, 0, 1000, 9);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 2000, cols: 5000 });
    expect(cfg?.data.series.length, note).toBe(256);
    expect(note).not.toMatch(/stopped reading early/i);
    expect(sheet.served, "cells asked for").toBeLessThanOrEqual(CAP);
  }, 60000);

  it("with rows 1-300 hidden as well", async () => {
    sheet.reset();
    table(300, 0, 1000, 9);
    for (let r = 1; r <= 300; r++) sheet.hiddenRows.add(r);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 2000, cols: 5000 });
    expect(cfg?.data.series.length, note).toBe(256);
    expect(note).not.toMatch(/stopped reading early/i);
    expect(sheet.served, "cells asked for").toBeLessThanOrEqual(CAP);
  }, 60000);

  it("data to the right of the first window: 100 series that start at column 4500", async () => {
    sheet.reset();
    table(0, 4500, 100, 5);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 300, cols: 5000 });
    expect(cfg?.data.series.length, note).toBe(100);
    expect(cfg?.data.categories.length).toBe(5);
    expect(note).not.toMatch(/stopped reading early/i);
    expect(sheet.served, "cells asked for").toBeLessThanOrEqual(CAP);
  }, 60000);

  it("data past a blank lead-in in both directions", async () => {
    sheet.reset();
    table(900, 4600, 300, 6);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 2000, cols: 5000 });
    expect(cfg?.data.series.length, note).toBe(256);
    expect(cfg?.data.categories.length).toBe(6);
    expect(note).not.toMatch(/stopped reading early/i);
    expect(sheet.served, "cells asked for").toBeLessThanOrEqual(CAP);
  }, 60000);

  it("a selection with nothing in it is read once and says nothing was found, not that it stopped", async () => {
    sheet.reset();
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 2000, cols: 5000 });
    expect(cfg).toBeUndefined();
    expect(note).not.toMatch(/stopped reading early/i);
    expect(sheet.served, "cells asked for").toBeLessThanOrEqual(257 * 4097);
  }, 60000);
});

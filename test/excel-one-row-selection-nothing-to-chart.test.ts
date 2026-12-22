// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, key, sheet } from "./helpers/excel-fake-sheet";

/**
 * "Stopped reading early ... select just the cells that hold the data" is only true of a selection a chart could come
 * out of: two rows AND two columns, in either orientation. One row wide with the data far along it (not transposed),
 * or one column wide transposed, has no series however far it reads, so the answer is "nothing to chart".
 */
beforeAll(installExcel);

describe("a selection with fewer than two rows or two columns", () => {
  it("one row, not transposed, too wide to read in one go has nothing to chart", async () => {
    sheet.reset();
    sheet.cells.set(key(0, 5000), "H");
    for (let c = 5001; c < 15800; c++) sheet.cells.set(key(0, c), c);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 1, cols: 16000 });
    expect(cfg).toBeUndefined();
    expect(note).toMatch(/nothing to chart in/);
    expect(note).not.toMatch(/stopped reading early/i);
  });

  it("one column, transposed, too tall to read in one go has nothing to chart", async () => {
    sheet.reset();
    sheet.cells.set(key(5000, 0), "H");
    for (let r = 5001; r < 12000; r++) sheet.cells.set(key(r, 0), r);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 13000, cols: 1 }, true);
    expect(cfg).toBeUndefined();
    expect(note).toMatch(/nothing to chart in/);
    expect(note).not.toMatch(/stopped reading early/i);
  });

  it("two rows too wide to read in one go still says it stopped reading early", async () => {
    sheet.reset();
    sheet.cells.set(key(0, 5000), "H");
    for (let c = 5001; c < 15800; c++) sheet.cells.set(key(0, c), c);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 2, cols: 16000 });
    expect(cfg).toBeUndefined();
    expect(note).toMatch(/stopped reading early/i);
  });
});

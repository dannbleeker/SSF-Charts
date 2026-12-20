// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, key, sheet } from "./helpers/excel-fake-sheet";

/**
 * "Stopped reading early ... select just the cells that hold the data" is for a window that ended before the
 * data did. A selection one column wide (one row wide, transposed) has no series however far it is read, so
 * telling its owner to select less is wrong: the answer is the plain "nothing to chart".
 */
beforeAll(installExcel);

describe("a selection too narrow to chart", () => {
  it("one column A1:A2000 with a header at row 301 and numbers to row 1700 has nothing to chart", async () => {
    sheet.reset();
    sheet.cells.set(key(300, 0), "H");
    for (let r = 301; r < 1700; r++) sheet.cells.set(key(r, 0), r);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 2000, cols: 1 });
    expect(cfg).toBeUndefined();
    expect(note).toMatch(/nothing to chart in/);
    expect(note).not.toMatch(/stopped reading early/i);
  });

  it("one row, transposed, is the same", async () => {
    sheet.reset();
    sheet.cells.set(key(0, 300), "H");
    for (let c = 301; c < 1700; c++) sheet.cells.set(key(0, c), c);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 1, cols: 2000 }, true);
    expect(cfg).toBeUndefined();
    expect(note).toMatch(/nothing to chart in/);
    expect(note).not.toMatch(/stopped reading early/i);
  });
});

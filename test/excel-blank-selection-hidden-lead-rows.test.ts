// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, sheet } from "./helpers/excel-fake-sheet";

/**
 * A selection with no value in it has no data box to cut the window to. The blank "box" is only where to stop
 * looking, and cutting the window to its 257 rows left rows that were all hidden: A1:H900 with rows 1-300 hidden
 * said "Every row or column is hidden" though rows 301-900 are visible (and blank).
 */
beforeAll(installExcel);

describe("a blank selection whose first rows are hidden", () => {
  it("rows 1-300 hidden of A1:H900: the visible blank rows are found, nothing is claimed hidden", async () => {
    sheet.reset();
    for (let r = 0; r < 300; r++) sheet.hiddenRows.add(r);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 900, cols: 8 });
    expect(cfg).toBeUndefined();
    expect(note).not.toMatch(/Every row or column .* is hidden/);
    expect(note).toMatch(/nothing to chart/);
  });

  it("every row hidden still says so", async () => {
    sheet.reset();
    for (let r = 0; r < 900; r++) sheet.hiddenRows.add(r);
    const { note } = await generate({ r0: 0, c0: 0, rows: 900, cols: 8 });
    expect(note).toMatch(/Every row or column .* is hidden/);
  });
});

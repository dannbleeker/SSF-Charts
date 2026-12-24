// @vitest-environment jsdom
/**
 * Rows 1 to 300,000 hidden, a table at 300,001 to 300,006, A1:D300010 selected. The window scan gave up before the table and
 * the pane said "Every row or column in ... is hidden", which is false of the table it never reached; it is the "Stopped reading early"
 * case, and says to select just the cells that hold the data.
 */
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, key, sheet, table } from "./helpers/excel-fake-sheet";

beforeAll(installExcel);

describe("a long run of hidden rows before a table", () => {
  it("says the read stopped early, not that every row is hidden", async () => {
    sheet.reset();
    for (let r = 0; r < 300000; r++) sheet.hiddenRows.add(r);
    table(300000, 0, 3, 3);
    sheet.cells.set(key(0, 0), "");
    const out = await generate({ r0: 0, c0: 0, rows: 300010, cols: 4 });
    expect(out.cfg).toBeUndefined();
    expect(out.note).not.toMatch(/is hidden or filtered out/);
    expect(out.note).toMatch(/Stopped reading early/);
    expect(out.note).toMatch(/Select just the cells that hold the data/);
  }, 60000);

  it("CONTROL: every row of a small selection hidden still says so", async () => {
    sheet.reset();
    table(0, 0, 3, 3);
    for (let r = 0; r < 10; r++) sheet.hiddenRows.add(r);
    const out = await generate({ r0: 0, c0: 0, rows: 4, cols: 4 });
    expect(out.note).toMatch(/is hidden or filtered out/);
  });
});

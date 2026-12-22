// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, sheet, table } from "./helpers/excel-fake-sheet";
import { cellCap, readSized } from "../src/excel/selection-window";

/**
 * A small table far from the corner of a big selection costs what it holds, not what lies in front of it.
 * The used-range hint tells the window where the data is and the window grows toward it, but the grids
 * it builds were the whole window with the blank lead-in filled in: a 3 x 3 table at (10000, 1000) of a
 * 12000 x 2000 selection held 20 million cells per grid (three grids, six seconds), and one in the far
 * corner of a whole-sheet-sized selection would hold billions and run the pane out of memory. The cap on
 * the cells asked of the host counted only the data's box, so nothing stopped it.
 */
beforeAll(installExcel);

const NEED = [257, 4097] as const;

/** The cells a reading holds, per grid, and the cells in all three. */
async function held(rows: number, cols: number) {
  let out: { cells: number[]; asked: number } | undefined;
  await (
    globalThis as unknown as { Excel: { run: (cb: (c: Excel.RequestContext) => Promise<void>) => Promise<void> } }
  ).Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load("rowCount,columnCount");
    const reading = await readSized(context, range, { rows, cols }, true, NEED[0], NEED[1]);
    const count = (g?: unknown[][]) => (g ?? []).reduce((n, row) => n + row.length, 0);
    const { values, numberFormat, text } = reading!.grids;
    out = { cells: [count(values ?? []), count(numberFormat), count(text)], asked: reading!.cells };
  });
  return out!;
}

describe("a table far from the corner of a bounded selection", () => {
  it("12000 x 2000 with a 3 x 3 table at (10000, 1000): the grids hold no more than the cap", async () => {
    sheet.reset();
    table(10000, 1000, 2, 2);
    sheet.selection = { r0: 0, c0: 0, rows: 12000, cols: 2000 };
    const t = await held(12000, 2000);
    for (const n of t.cells) expect(n, "cells held in one grid").toBeLessThanOrEqual(cellCap(NEED[0], NEED[1]));
  }, 60000);

  it("the chart is the 3 x 3 table", async () => {
    sheet.reset();
    table(10000, 1000, 2, 2);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 12000, cols: 2000 });
    expect(cfg?.data.categories, note).toEqual(["C1", "C2"]);
    expect(cfg?.data.series.length).toBe(2);
    expect(JSON.stringify(cfg?.data.series)).toMatch(/"S1"[\s\S]*"S2"/);
    expect(note).not.toMatch(/stopped reading early/i);
  }, 60000);

  it("a selection the size of the sheet's corner, with the table in the far corner, is read in a few cells", async () => {
    sheet.reset();
    table(262140, 16370, 2, 2);
    sheet.selection = { r0: 0, c0: 0, rows: 262144, cols: 16384 };
    const t = await held(262144, 16384);
    for (const n of t.cells) expect(n, "cells held in one grid").toBeLessThanOrEqual(cellCap(NEED[0], NEED[1]));
  }, 120000);
});

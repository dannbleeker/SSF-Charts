// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, key, sheet, table } from "./helpers/excel-fake-sheet";
import { cellCap, readSized } from "../src/excel/selection-window";

/**
 * The cells HELD are bounded by the cap, not only the cells asked. The first window of a wide selection
 * is read blind, 257 x 4097, before the used range says the data is 4 columns wide. The window then grew
 * down to the visible rows it needed (far, when most rows are filtered out) and every strip was blank-
 * filled at the old width: 4,953,273 cells per grid held against a cap of 2,105,858, and about 1e9 with
 * 99% of the rows filtered. The window now ends at the data's far edges, and the held grids with it.
 */
beforeAll(installExcel);

const NEED = [257, 4097] as const;
const cap = cellCap(NEED[0], NEED[1]);
const count = (g?: unknown[][]) => (g ?? []).reduce((n, row) => n + row.length, 0);

/** The cells a reading holds in each grid, and what was asked of the host, for a selection from A1. */
async function held(rows: number, cols: number) {
  let out: { grids: number[]; asked: number; width: number } | undefined;
  await (
    globalThis as unknown as { Excel: { run: (cb: (c: Excel.RequestContext) => Promise<void>) => Promise<void> } }
  ).Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load("rowCount,columnCount");
    const reading = await readSized(context, range, { rows, cols }, true, NEED[0], NEED[1]);
    const { values, numberFormat, text } = reading!.grids;
    out = {
      grids: [count(values ?? []), count(numberFormat), count(text)],
      asked: reading!.cells,
      width: values?.[0]?.length ?? 0,
    };
  });
  return out!;
}

/** A 3 x 3 table at row 1000, a stray cell at row 90000, and every other row from 300 on hidden. */
function filteredSheet(every: number) {
  sheet.reset();
  table(1000, 0, 3, 3);
  sheet.cells.set(key(90000, 1), "x");
  for (let r = 300; r < 100000; r++) if ((r - 300) % every !== 0) sheet.hiddenRows.add(r);
  for (let r = 1000; r < 1004; r++) sheet.hiddenRows.delete(r);
}

describe("held cells stay within the cap", () => {
  it("half the rows hidden: each grid holds no more than the cap, and none of it is past the data", async () => {
    filteredSheet(2);
    sheet.selection = { r0: 0, c0: 0, rows: 100000, cols: 4097 };
    const t = await held(100000, 4097);
    for (const n of t.grids) expect(n, `cells held in one grid (${JSON.stringify(t)})`).toBeLessThanOrEqual(cap);
    expect(t.width, "the window ends at the data's far column").toBeLessThanOrEqual(4);
  }, 120000);

  it("99% of the rows hidden: still bounded", async () => {
    filteredSheet(100);
    sheet.selection = { r0: 0, c0: 0, rows: 100000, cols: 4097 };
    const t = await held(100000, 4097);
    for (const n of t.grids) expect(n, `cells held in one grid (${JSON.stringify(t)})`).toBeLessThanOrEqual(cap);
  }, 120000);

  it("the chart is still the 3 x 3 table and the note still counts what was left out", async () => {
    filteredSheet(2);
    const { cfg, note } = await generate({ r0: 0, c0: 0, rows: 100000, cols: 4097 });
    expect(cfg?.data.categories, note).toEqual(["C1", "C2", "C3"]);
    expect(cfg?.data.series.length).toBe(3);
    expect(note).toMatch(/left out: \d+ hidden or filtered-out rows?/);
  }, 120000);
});

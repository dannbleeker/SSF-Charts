import { describe, expect, it } from "vitest";
import type { ChartData } from "../src/core/types";
import { chartClipNotes, growNote, sheetWindow, windowNote } from "../src/taskpane/sheet-budget";
import { dataToSheet } from "../src/taskpane/sheet-model";

/** Blank rows between stacks and the "100%=" row are rows of the sheet and no series; the notes counted them as series. */
const stacks = (series: number, per: number, categories: number): ChartData => ({
  categories: Array.from({ length: categories }, (_, i) => `C${i}`),
  hundredPercent: Array.from({ length: categories }, () => 100),
  series: Array.from({ length: series }, (_, i) => ({
    name: `S${i}`,
    stack: Math.floor(i / per),
    values: Array.from({ length: categories }, () => 1),
  })),
});

describe("a sheet of stacks", () => {
  it("says how many series the window shows, the same way wherever it is said", () => {
    const data = stacks(30, 3, 1000);
    const { cells } = dataToSheet(data);
    const w = sheetWindow(cells)!;
    const shown = cells.slice(1, w.rows).filter((r) => /^S\d/.test(r[0])).length;
    expect(windowNote(w, cells)[1]).toMatchObject({ shownSeries: shown, series: 30 });
    expect(chartClipNotes(data, cells)).toEqual([windowNote(w, cells)]);
  });

  it("takes another row while it holds fewer series than a chart does", () => {
    const { cells } = dataToSheet(stacks(200, 2, 2));
    expect(cells.length - 1).toBeGreaterThan(256);
    expect(growNote(cells, "row")).toBeNull();
    // Rows added and not yet typed in are series to come.
    const ready = [...cells, ...Array.from({ length: 56 }, () => ["", "", ""])];
    expect(growNote(ready, "row")?.[0]).toMatch(/holds at most/);
  });
});

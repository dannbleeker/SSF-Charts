// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import type { ChartData } from "../src/core/types";
import { dataToSheet } from "../src/taskpane/sheet-model";
import { chartClipNotes, clipChartData, MAX_SHEET_CELLS } from "../src/taskpane/sheet-budget";
import { t } from "../src/taskpane/i18n";
import { MAX_SERIES } from "../src/core/chart";
import { $, bootPane, importConfig } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

const clipNotes = (data: ChartData) => chartClipNotes(data, dataToSheet(data).cells);

/**
 * A config is as hostile as whoever wrote it (Import JSON, a #c= link, a deck's tag, a template): 0.6 MB of
 * 50,000 categories x 2 series mounted 150,003 <input>s in 12-20 s. A chart holds at most what the engine does and
 * the grid mounts at most MAX_SHEET_CELLS of it (a window, see datasheet-window-keeps-chart-data.test.ts); both say so.
 */
const big = (categories: number, series: number): ChartData => ({
  categories: Array.from({ length: categories }, (_, i) => "c" + i),
  series: Array.from({ length: series }, (_, s) => ({
    name: "s" + s,
    values: Array.from({ length: categories }, (_, i) => i % 9),
  })),
});
const cellCount = (cells: string[][]) => cells.reduce((n, r) => n + r.length, 0);

describe("a config larger than the datasheet mounts", () => {
  it("dataToSheet keeps the first 4096 categories", () => {
    const { cells } = dataToSheet(big(50_000, 2));
    expect(cells[0].length).toBe(4097);
    expect(cells.length).toBe(3);
  });

  it("many series are cut to the engine's 256, keeping the first ones, and the sheet may pass the grid's budget", () => {
    const { cells } = dataToSheet(big(400, 300));
    expect(cells.length).toBe(MAX_SERIES + 1);
    expect(cellCount(cells)).toBeGreaterThan(MAX_SHEET_CELLS);
    expect(cells[1][0]).toBe("s0");
  });

  it("a config that fits is returned untouched and draws no note", () => {
    const data = big(100, 5);
    expect(clipChartData(data)).toBe(data);
    expect(clipNotes(data)).toEqual([]);
  });

  it("a config past the budget but within the engine is returned whole, with a window note", () => {
    const data = big(2000, 12);
    expect(clipChartData(data)).toBe(data);
    expect(clipNotes(data)[0][0]).toContain("The sheet shows the first {shownSeries} series");
  });

  it("the note names what was kept, of what there was", () => {
    const note = clipNotes(big(50_000, 2))[0];
    expect(note[0]).toContain("Opened the first {series} series and {categories}");
    expect(note[1]).toMatchObject({ series: 2, categories: "4096 categories", wasSeries: 2, wasCategories: 50_000 });
  });

  it("one category kept of many series is '1 category', never '1 categories'", () => {
    const [key, params] = clipNotes(big(1, 300))[0];
    const said = t(key, params);
    expect(said).toContain("Opened the first 256 series and 1 category of 300 × 1;");
    expect(said).not.toMatch(/\b1 categories\b/);
  });

  it("Import JSON mounts a bounded grid, fast, and says what it left out", async () => {
    installHost([makeSlide("s1")], []);
    await bootPane();
    const t = performance.now();
    await importConfig({ kind: "clustered", data: big(50_000, 2) });
    const ms = performance.now() - t - 150;
    const inputs = document.querySelectorAll("#datasheet input").length;
    expect(inputs).toBeLessThanOrEqual(MAX_SHEET_CELLS);
    // Alone this is about a second; the bound is loose because the suite runs beside others. The input count is the proof.
    expect(ms).toBeLessThan(10_000);
    expect($("host-note").textContent).toContain("Opened the first 2 series and 4096 categories of 2 × 50000");
  }, 120000);
});

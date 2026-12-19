// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import type { ChartData } from "../src/core/types";
import { dataToSheet } from "../src/taskpane/datasheet";
import { chartClipNote, clipChartData, MAX_SHEET_CELLS } from "../src/taskpane/sheet-budget";
import { $, bootPane, importConfig } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * A config is as hostile as whoever wrote it (Import JSON, a #c= link, a deck's tag, a template): 0.6 MB of
 * 50,000 categories x 2 series mounted 150,003 <input>s in 12-20 s. The datasheet holds a bounded sheet and says so.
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
  it("dataToSheet keeps the first 4096 categories and never passes the cell budget", () => {
    const { cells } = dataToSheet(big(50_000, 2));
    expect(cells[0].length).toBe(4097);
    expect(cells.length).toBe(3);
    expect(cellCount(cells)).toBeLessThanOrEqual(MAX_SHEET_CELLS);
  });

  it("many series are cut to the budget as well, keeping the first ones", () => {
    const { cells } = dataToSheet(big(400, 300));
    expect(cells.length).toBeLessThan(300);
    expect(cellCount(cells)).toBeLessThanOrEqual(MAX_SHEET_CELLS);
    expect(cells[1][0]).toBe("s0");
  });

  it("a config that fits is returned untouched and draws no note", () => {
    const data = big(100, 5);
    expect(clipChartData(data)).toBe(data);
    expect(chartClipNote(data)).toBeNull();
  });

  it("the note names what was kept, of what there was", () => {
    const note = chartClipNote(big(50_000, 2))!;
    expect(note[0]).toContain("Opened the first {series} series and {categories} categories");
    expect(note[1]).toMatchObject({ series: 2, categories: 4096, wasSeries: 2, wasCategories: 50_000 });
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

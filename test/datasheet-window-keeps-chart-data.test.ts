// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import type { ChartData } from "../src/core/types";
import { MAX_SHEET_CELLS } from "../src/taskpane/sheet-budget";
import { $, bootPane, exportCfg, importConfig, sleep, typeInto } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * The 20,000-cell budget limits what the GRID MOUNTS, not the chart. A chart within the engine's limits but past
 * the budget (12 series x 2000 categories is 24,000 cells) opened as 8 series, and Update wrote the 8 back over
 * the slide: changing only the title deleted four series. The pane now keeps the whole sheet and the grid shows a
 * window of it; edits in the window land on the same cell of the whole, and the edits the window cannot carry
 * (+ Row, + Column, Transpose) are refused with a note rather than done to part of the data.
 */
const big = (categories: number, series: number): ChartData => ({
  categories: Array.from({ length: categories }, (_, i) => "c" + i),
  series: Array.from({ length: series }, (_, s) => ({
    name: "s" + s,
    values: Array.from({ length: categories }, (_, i) => (i + s) % 9),
  })),
});

const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const inputs = () => document.querySelectorAll("#datasheet input").length;
const press = (label: string) =>
  [...document.querySelectorAll<HTMLButtonElement>("#datasheet button")].find((b) => b.textContent === label)!.click();
const undo = () =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true, cancelable: true }));
const noteText = () => $("host-note").textContent ?? "";

/** Opens the chart in the one pane this file boots: a pane per test piled up 20,000-input grids until the worker ran out of heap. */
async function open(categories: number, series: number, kind = "line") {
  await importConfig({ kind, data: big(categories, series) });
}

describe("a chart past the grid's cell budget keeps all of its data", () => {
  beforeAll(async () => {
    installHost([makeSlide("s1")], []);
    await bootPane();
  });

  it("12 x 2000: the grid mounts a window, the title change exports all 12 x 2000, and the note says so", async () => {
    await open(2000, 12);
    expect(inputs()).toBeLessThanOrEqual(MAX_SHEET_CELLS);
    expect(inputs()).toBeLessThan(13 * 2001);
    expect(noteText()).toContain("The sheet shows the first 8 series and 2000 categories of 12 × 2000");
    expect(noteText()).toContain("the chart keeps all of its data");
    await typeInto($<HTMLInputElement>("chart-title"), "Renamed");
    const cfg = exportCfg();
    expect(cfg.title).toBe("Renamed");
    expect(cfg.data.series.length).toBe(12);
    expect(cfg.data.categories.length).toBe(2000);
    expect(cfg.data.series.every((s: { values: unknown[] }) => s.values.length === 2000)).toBe(true);
    expect(cfg.data.series[11].values[1999]).toBe((1999 + 11) % 9);
  }, 120000);

  it("60 x 400 keeps its 60 series", async () => {
    await open(400, 60, "clustered");
    expect(exportCfg().data.series.length).toBe(60);
    expect(exportCfg().data.categories.length).toBe(400);
  }, 120000);

  it("past the engine's limits it is cut to them, and the note says both", async () => {
    await open(400, 300, "clustered");
    const cfg = exportCfg();
    expect(cfg.data.series.length).toBe(256);
    expect(noteText()).toContain("Opened the first 256 series and 400 categories of 300 × 400");
    expect(noteText()).toContain("the chart keeps all of them");
  }, 120000);

  it("a cell edited in the window is that cell of the whole data, and nothing else moves", async () => {
    await open(2000, 12);
    const before = exportCfg().data;
    await typeInto(cell(2, 3), "77");
    const after = exportCfg().data;
    expect(after.series.length).toBe(12);
    expect(after.categories.length).toBe(2000);
    expect(after.series[1].values[2]).toBe(77);
    after.series[1].values[2] = before.series[1].values[2];
    expect(after).toEqual(before);
  }, 120000);

  it("+ Row, + Column and Transpose are refused with a note and change nothing", async () => {
    await open(2000, 12);
    const before = exportCfg().data;
    for (const label of ["+ Row", "+ Column", "⇄ Transpose"]) {
      press(label);
      expect(noteText()).toContain("This chart has more data than the sheet can show (12 series × 2000 categories)");
      expect(noteText()).toContain("Nothing was changed");
      expect(exportCfg().data).toEqual(before);
    }
  }, 120000);

  it("a paste that would grow the windowed sheet is cut at its extent and never shrinks it", async () => {
    await open(2000, 12);
    const before = exportCfg().data;
    const ev = new Event("paste", { bubbles: true, cancelable: true }) as Event & { clipboardData: unknown };
    ev.clipboardData = { getData: () => Array.from({ length: 30 }, () => "5\t5\t5").join("\n") };
    cell(1, 1).dispatchEvent(ev);
    await sleep(150);
    const after = exportCfg().data;
    expect(after.series.length).toBe(12);
    expect(after.categories.length).toBe(2000);
    expect(after.series[0].values.slice(0, 3)).toEqual([5, 5, 5]);
    // The block reached the last series (row 12), and went no further than the sheet already extended.
    expect(after.series[11].values.slice(0, 3)).toEqual([5, 5, 5]);
    expect(after.series[11].values.slice(3)).toEqual(before.series[11].values.slice(3));
  }, 120000);

  it("- Column acts on the whole sheet", async () => {
    await open(2000, 12);
    cell(1, 2).focus();
    press("− Column");
    const after = exportCfg().data;
    expect(after.series.length).toBe(12);
    expect(after.categories.length).toBe(1999);
    expect(after.categories[1]).toBe("c2");
    expect(after.series[11].values.length).toBe(1999);
  }, 120000);

  it("undo puts the whole data back, for a cell edit and for a column removed", async () => {
    await open(2000, 12);
    const before = exportCfg().data;
    await typeInto(cell(1, 1), "55");
    expect(exportCfg().data.series[0].values[0]).toBe(55);
    undo();
    await sleep(50);
    expect(exportCfg().data).toEqual(before);
    cell(1, 2).focus();
    press("− Column");
    expect(exportCfg().data.categories.length).toBe(1999);
    undo();
    await sleep(50);
    const restored = exportCfg().data;
    expect(restored.series.length).toBe(12);
    expect(restored.categories.length).toBe(2000);
    expect(restored).toEqual(before);
  }, 120000);
});

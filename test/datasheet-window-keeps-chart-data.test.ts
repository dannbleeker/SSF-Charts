// @vitest-environment jsdom
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import type { ChartData } from "../src/core/types";
import { $, bootPane, exportCfg, importConfig, sleep, typeInto } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * The 20,000-cell budget limits what the GRID MOUNTS, not the chart. A chart within the engine's limits but past
 * the budget (12 series x 2000 categories is 24,000 cells) opened as 8 series, and Update wrote the 8 back over
 * the slide: changing only the title deleted four series. The pane now keeps the whole sheet and the grid shows a
 * window of it; edits in the window land on the same cell of the whole, and the edits the window cannot carry
 * (+ Row, + Column, Transpose) are refused with a note rather than done to part of the data.
 *
 * The shapes are the real ones at small scale: the grid's cell budget is lowered to 400 (setCellBudgetForTest), so
 * 12 series x 40 categories (13 x 41 = 533 cells) is windowed to 8 series x 40 categories exactly as 12 x 2000 is at
 * 20,000, with ~400 inputs a test instead of 20,000. (12 x 2000 at the real budget took 17 s in jsdom, too slow to
 * run here; datasheet-config-size-cap.test.ts still checks the unlowered constant.)
 */
const BUDGET = 400;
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

/** Opens the chart in the one pane this file boots, with the grid's budget at `cells`. */
async function open(categories: number, series: number, kind = "line", cells = BUDGET) {
  // The pane's own copy of the module (bootPane resets the registry), not the one imported above.
  (await import("../src/taskpane/sheet-budget")).setCellBudgetForTest(cells);
  await importConfig({ kind, data: big(categories, series) });
}

describe("a chart past the grid's cell budget keeps all of its data", () => {
  beforeAll(async () => {
    installHost([makeSlide("s1")], []);
    await bootPane();
  });
  afterAll(async () => {
    (await import("../src/taskpane/sheet-budget")).setCellBudgetForTest();
  });

  it("12 x 40 at budget 400: the grid mounts a window, the title change exports all of it, and the note says so", async () => {
    await open(40, 12);
    expect(inputs()).toBeLessThanOrEqual(BUDGET);
    expect(inputs()).toBe(9 * 41);
    expect(noteText()).toContain("The sheet shows the first 8 series and 40 categories of 12 × 40");
    expect(noteText()).toContain("the chart keeps all of its data");
    await typeInto($<HTMLInputElement>("chart-title"), "Renamed");
    const cfg = exportCfg();
    expect(cfg.title).toBe("Renamed");
    expect(cfg.data.series.length).toBe(12);
    expect(cfg.data.categories.length).toBe(40);
    expect(cfg.data.series.every((s: { values: unknown[] }) => s.values.length === 40)).toBe(true);
    expect(cfg.data.series[11].values[39]).toBe((39 + 11) % 9);
  }, 60000);

  it("30 x 20 keeps its 30 series", async () => {
    await open(20, 30, "clustered");
    expect(inputs()).toBeLessThanOrEqual(BUDGET);
    expect(exportCfg().data.series.length).toBe(30);
    expect(exportCfg().data.categories.length).toBe(20);
  }, 60000);

  it("past the engine's limits it is cut to them, and the note says both", async () => {
    await open(5, 300, "clustered");
    // Read before the export below, which has a note of its own.
    const opened = noteText();
    expect(opened).toContain("Opened the first 256 series and 5 categories of 300 × 5");
    expect(opened).toContain("the chart keeps all of them");
    expect(exportCfg().data.series.length).toBe(256);
  }, 60000);

  it("a cell edited in the window is that cell of the whole data, and nothing else moves", async () => {
    await open(40, 12);
    const before = exportCfg().data;
    await typeInto(cell(2, 3), "77");
    const after = exportCfg().data;
    expect(after.series.length).toBe(12);
    expect(after.categories.length).toBe(40);
    expect(after.series[1].values[2]).toBe(77);
    after.series[1].values[2] = before.series[1].values[2];
    expect(after).toEqual(before);
  }, 60000);

  it("+ Row, + Column and Transpose are refused with a note and change nothing", async () => {
    await open(40, 12);
    const before = exportCfg().data;
    for (const label of ["+ Row", "+ Column", "⇄ Transpose"]) {
      press(label);
      expect(noteText()).toContain("This chart has more data than the sheet can show (12 series × 40 categories)");
      expect(noteText()).toContain("Nothing was changed");
      expect(exportCfg().data).toEqual(before);
    }
  }, 60000);

  it("a paste that would grow the windowed sheet is cut at its extent and never shrinks it", async () => {
    await open(40, 12);
    const before = exportCfg().data;
    const ev = new Event("paste", { bubbles: true, cancelable: true }) as Event & { clipboardData: unknown };
    ev.clipboardData = { getData: () => Array.from({ length: 30 }, () => "5\t5\t5").join("\n") };
    cell(1, 1).dispatchEvent(ev);
    await sleep(150);
    const after = exportCfg().data;
    expect(after.series.length).toBe(12);
    expect(after.categories.length).toBe(40);
    expect(after.series[0].values.slice(0, 3)).toEqual([5, 5, 5]);
    // The block reached the last series (row 12), and went no further than the sheet already extended.
    expect(after.series[11].values.slice(0, 3)).toEqual([5, 5, 5]);
    expect(after.series[11].values.slice(3)).toEqual(before.series[11].values.slice(3));
  }, 60000);

  it("- Column acts on the whole sheet", async () => {
    await open(40, 12);
    cell(1, 2).focus();
    press("− Column");
    const after = exportCfg().data;
    expect(after.series.length).toBe(12);
    expect(after.categories.length).toBe(39);
    expect(after.categories[1]).toBe("c2");
    expect(after.series[11].values.length).toBe(39);
  }, 60000);

  it("undo puts the whole data back, for a cell edit and for a column removed", async () => {
    await open(40, 12);
    const before = exportCfg().data;
    await typeInto(cell(1, 1), "55");
    expect(exportCfg().data.series[0].values[0]).toBe(55);
    undo();
    await sleep(50);
    expect(exportCfg().data).toEqual(before);
    cell(1, 2).focus();
    press("− Column");
    expect(exportCfg().data.categories.length).toBe(39);
    undo();
    await sleep(50);
    const restored = exportCfg().data;
    expect(restored.series.length).toBe(12);
    expect(restored.categories.length).toBe(40);
    expect(restored).toEqual(before);
  }, 60000);
});

// @vitest-environment jsdom
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import type { ChartData } from "../src/core/types";
import { bootPane, exportCfg, importConfig } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * "− Row" / "− Column" act at the last focused cell. That cell is gone when a new chart opens in a window (or the
 * grid is rebuilt smaller): the buttons must not then delete a series or category the grid never showed.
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
// bootPane resets the module registry, so the budget switch has to come from the pane's own copy of the module.
const budget = async (n?: number) => (await import("../src/taskpane/sheet-budget")).setCellBudgetForTest(n);
const press = (label: string) =>
  [...document.querySelectorAll<HTMLButtonElement>("#datasheet button")].find((b) => b.textContent === label)!.click();

describe("the cursor never points past the mounted window", () => {
  beforeAll(async () => {
    installHost([makeSlide("s1")], []);
    await bootPane();
  });
  afterAll(() => budget());

  it("− Row after opening a windowed chart does not delete a series the grid never showed", async () => {
    await budget(400);
    await importConfig({ kind: "clustered", data: big(10, 12) });
    cell(12, 3).focus();
    await importConfig({ kind: "clustered", data: big(40, 12) });
    expect(document.querySelector('#datasheet input[data-row="12"]')).toBeNull();
    press("− Row");
    expect(exportCfg().data.series.length, "a hidden series was removed by − Row").toBe(12);
  }, 60000);

  it("− Column likewise", async () => {
    await budget(400);
    await importConfig({ kind: "clustered", data: big(15, 20) });
    cell(1, 15).focus();
    await importConfig({ kind: "clustered", data: big(25, 29) });
    press("− Column");
    expect(exportCfg().data.categories.length, "a hidden category was removed").toBe(25);
  }, 60000);

  it("a cursor on a cell the window still shows keeps working", async () => {
    await budget(400);
    await importConfig({ kind: "clustered", data: big(40, 12) });
    cell(2, 3).focus();
    press("− Row");
    expect(exportCfg().data.series.length).toBe(11);
  }, 60000);
});

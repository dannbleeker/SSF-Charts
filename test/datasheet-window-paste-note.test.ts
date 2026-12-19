// @vitest-environment jsdom
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import type { ChartData } from "../src/core/types";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * A paste that would extend a sheet the grid shows only a window of is cut at the sheet's extent. The note must say
 * why: the sheet cannot grow while only part of the chart is shown, not "the datasheet holds at most N cells".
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
const budget = async (n?: number) => (await import("../src/taskpane/sheet-budget")).setCellBudgetForTest(n);
const paste = (text: string) => {
  const ev = new Event("paste", { bubbles: true, cancelable: true }) as Event & { clipboardData: unknown };
  ev.clipboardData = { getData: () => text };
  cell(1, 1).dispatchEvent(ev);
};

describe("the note for a paste cut on a windowed sheet", () => {
  beforeAll(async () => {
    installHost([makeSlide("s1")], []);
    await bootPane();
  });
  afterAll(() => budget());

  it("says the sheet cannot grow while part of the chart is shown", async () => {
    await budget(400);
    await importConfig({ kind: "line", data: big(40, 12) });
    paste(Array.from({ length: 30 }, () => "5\t5\t5").join("\n"));
    await sleep(150);
    const text = $("host-note").textContent ?? "";
    expect(text).toContain("can't grow while only part of the chart is shown");
    expect(text).not.toContain("holds at most");
  }, 60000);

  it("a paste cut by the cell budget of a whole sheet keeps the budget wording", async () => {
    await budget(400);
    await importConfig({ kind: "line", data: big(10, 3) });
    paste(Array.from({ length: 30 }, () => Array.from({ length: 30 }, () => "5").join("\t")).join("\n"));
    await sleep(150);
    expect($("host-note").textContent ?? "").toContain("holds at most");
  }, 60000);
});

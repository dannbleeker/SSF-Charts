// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import type { ChartConfig } from "../src/core/types";
import { transposeSideChannels } from "../src/taskpane/transpose-meta";

// Per-point colours and fractional Gantt days are per CELL, so they move with the cell: a "100%=" row or a blank stack separator
// is a row of the sheet and a category of the swapped one, but no series, so a series index is not the row to read them by.

afterAll(async () => {
  await new Promise((r) => setTimeout(r, 250));
});
const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;
async function bootPane() {
  try {
    window.localStorage.clear();
  } catch {
    /* */
  }
  window.history.replaceState({}, "", "/taskpane.html");
  const parsed = new DOMParser().parseFromString(readFileSync("src/taskpane/taskpane.html", "utf8"), "text/html");
  parsed.querySelectorAll("script").forEach((s) => s.remove());
  document.body.innerHTML = parsed.body.innerHTML;
  vi.resetModules();
  const app = await import("../src/taskpane/app");
  await app.harnessReady;
}
const importConfig = (cfg: Partial<ChartConfig>) => {
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(cfg);
  $("json-import").click();
};
const exportConfig = (): ChartConfig => {
  $("json-export").click();
  return JSON.parse(($("json-io") as HTMLTextAreaElement).value);
};
const transpose = () =>
  [...document.querySelectorAll<HTMLButtonElement>("#datasheet button")]
    .find((b) => b.textContent === "⇄ Transpose")!
    .click();

const red = ["#ff0000", null, null];

describe("⇄ Transpose puts a per-point colour on the row it was typed against", () => {
  it("a 100%= row: the red of series A lands on A, not on the row before it", async () => {
    await bootPane();
    importConfig({
      kind: "stacked",
      width: 480,
      height: 300,
      data: {
        categories: ["x", "y", "z"],
        hundredPercent: [10, 10, 10],
        series: [
          { name: "A", values: [1, 2, 3], colors: red as never },
          { name: "B", values: [4, 5, 6] },
        ],
      },
    });
    transpose();
    const once = exportConfig().data;
    expect(once.categories).toEqual(["100%=", "A", "B"]);
    expect(once.series[0].colors).toEqual([null, "#ff0000", null]);
    transpose();
    const twice = exportConfig().data;
    expect(twice.hundredPercent).toEqual([10, 10, 10]);
    expect(twice.series[0].colors).toEqual(red);
    expect(twice.series[1].colors).toBeUndefined();
  });

  it("a blank separator row: the colour of the series after it lands on that series", async () => {
    await bootPane();
    importConfig({
      kind: "stacked",
      width: 480,
      height: 300,
      data: {
        categories: ["x", "y"],
        series: [
          { name: "A", values: [1, 2], stack: 0 },
          { name: "B", values: [3, 4], stack: 1, colors: [null, "#00ff00"] as never },
        ],
      },
    });
    transpose();
    const once = exportConfig().data;
    expect(once.categories).toEqual(["A", "", "B"]);
    expect(once.series[1].colors).toEqual([null, null, "#00ff00"]);
    transpose();
    const twice = exportConfig().data;
    expect(twice.series[1].colors).toEqual([null, "#00ff00"]);
  });
});

describe("transposeSideChannels over the sheet's rows", () => {
  it("moves fractional days with their row, in both directions, and twice gives the start back", () => {
    // Sheet rows: 0 header, 1 "100%=", 2 series Start, 3 blank separator, 4 series End.
    const from = [false, false, true, false, true];
    const days = (a: number) => [a, null];
    const metas = [{ days: days(5.5) }, { days: [null, 7.25] }];
    // After the swap: header, one row per old category (both series rows).
    const to = [false, true, true];
    const once = transposeSideChannels([], metas, 2, 2, { from, to });
    // The swapped sheet's categories are the old rows 1..4: the Start cell is category 1, the End cell category 3.
    expect(once.seriesMeta[0]?.days).toEqual([null, 5.5, null, null]);
    expect(once.seriesMeta[1]?.days).toEqual([null, null, null, 7.25]);
    // And back: the sheet it returns to has the same four rows.
    const twice = transposeSideChannels(once.seriesColors, once.seriesMeta, 2, 4, { from: to, to: from }, false);
    expect(twice.seriesMeta.map((m) => m?.days)).toEqual([
      [5.5, null],
      [null, 7.25],
    ]);
  });
});

// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import type { ChartConfig } from "../src/core/types";

/**
 * Index-valued config fields (arrows, callouts, waterfall spacers, pie slices ...)
 * follow their category / series through "+ Column", "− Column", "+ Row", "− Row",
 * the way the series colours always have, and come back with an undo.
 */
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
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const btn = (label: string) =>
  [...document.querySelectorAll<HTMLButtonElement>("#datasheet button")].find((b) => b.textContent === label)!;
const press = (label: string, r: number, c: number) => {
  cell(r, c).dispatchEvent(new Event("focus"));
  btn(label).click();
};
const undo = () =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true, cancelable: true }));

const cats = ["A", "B", "C", "D", "E", "F"];
const one = { name: "S", values: [10, 12, 13, 15, 16, 18] };
const stacked = (decorations: ChartConfig["decorations"], extra: Partial<ChartConfig> = {}): Partial<ChartConfig> => ({
  kind: "stacked",
  width: 480,
  height: 300,
  data: { categories: cats, series: [one] },
  decorations,
  ...extra,
});

describe("category-indexed fields follow their column", () => {
  it("waterfall spacerIndices and detailGroups", async () => {
    await bootPane();
    importConfig({
      kind: "waterfall",
      width: 480,
      height: 300,
      data: { categories: cats, series: [{ name: "S", values: [10, 2, 3, 4, 5, 0] }] },
      waterfall: { totalIndices: [5], spacerIndices: [3], detailGroups: [{ of: 1, indices: [2, 3] }] },
    });
    press("+ Column", 1, 1);
    const out = exportConfig();
    expect(out.data.categories[4]).toBe("D");
    expect(out.waterfall?.spacerIndices).toEqual([4]);
    expect(out.waterfall?.detailGroups).toEqual([{ of: 2, indices: [3, 4] }]);
  });
  it("CAGR and difference arrows, on insert", async () => {
    await bootPane();
    importConfig(stacked({ totals: true, cagr: { from: 1, to: 4 }, difference: { from: 1, to: 4 } }));
    press("+ Column", 1, 1);
    const d = exportConfig().decorations;
    expect([d?.cagr?.from, d?.cagr?.to]).toEqual([2, 5]);
    expect([d?.difference?.from, d?.difference?.to]).toEqual([2, 5]);
  });
  it("difference arrow shifts back on remove, and is dropped when an end is removed", async () => {
    await bootPane();
    importConfig(stacked({ totals: true, difference: { from: 1, to: 4 } }));
    press("− Column", 1, 1);
    let d = exportConfig().decorations?.difference;
    expect([d?.from, d?.to]).toEqual([0, 3]);
    press("− Column", 1, 1); // now removes B, the arrow's start
    d = exportConfig().decorations?.difference;
    expect(d).toBeUndefined();
  });
  it("callouts move, and one on a removed column goes", async () => {
    await bootPane();
    importConfig(
      stacked({
        callouts: [
          { text: "x", category: 1 },
          { text: "y", category: 3 },
        ],
      }),
    );
    press("− Column", 1, 2); // removes B (index 1)
    expect(exportConfig().decorations?.callouts).toEqual([{ text: "y", category: 2 }]);
  });
  it("pie explode (1-based in the pane) and breakout", async () => {
    await bootPane();
    importConfig({
      kind: "pie",
      width: 400,
      height: 300,
      data: { categories: ["A", "B", "C", "D"], series: [{ name: "S", values: [1, 2, 3, 4] }] },
      pie: { explode: [2], breakout: [3] },
    });
    press("− Column", 1, 1);
    const pie = exportConfig().pie;
    expect(pie?.explode).toEqual([1]);
    expect(pie?.breakout).toEqual([2]);
  });
  it("an explode list typed with spaces keeps no empty parts when a column moves it", async () => {
    await bootPane();
    importConfig({
      kind: "pie",
      width: 400,
      height: 300,
      data: { categories: ["A", "B", "C", "D"], series: [{ name: "S", values: [1, 2, 3, 4] }] },
    });
    const box = [...document.querySelectorAll<HTMLInputElement>("input[type=text]")].find((i) =>
      i.placeholder.startsWith("e.g. 1"),
    )!;
    box.value = " 1, 3";
    box.dispatchEvent(new Event("input", { bubbles: true }));
    press("+ Column", 1, 0);
    const now = [...document.querySelectorAll<HTMLInputElement>("input[type=text]")].find((i) =>
      i.placeholder.startsWith("e.g. 1"),
    )!;
    expect(now.value).toBe("2,4");
  });
  it("forecastFrom and an x band follow; undo of the column edit gives them back", async () => {
    await bootPane();
    importConfig(stacked({ forecastFrom: 4, bands: [{ axis: "x", from: 1, to: 2 }] }));
    press("+ Column", 1, 1);
    let d = exportConfig().decorations;
    expect(d?.forecastFrom).toBe(5);
    expect(d?.bands).toEqual([{ axis: "x", from: 2, to: 3 }]);
    undo();
    d = exportConfig().decorations;
    expect(d?.forecastFrom).toBe(4);
    expect(d?.bands).toEqual([{ axis: "x", from: 1, to: 2 }]);
  });
});

describe("series-indexed fields follow their row", () => {
  const two = { kind: "stacked", width: 480, height: 300 } as const;
  const data = {
    categories: ["A", "B", "C"],
    series: [
      { name: "P", values: [1, 2, 3] },
      { name: "Q", values: [4, 5, 6] },
      { name: "R", values: [7, 8, 9] },
    ],
  };
  it("a row inserted in front moves cagr.series, callout series, variance and fillBetween", async () => {
    await bootPane();
    importConfig({
      ...two,
      data,
      decorations: {
        cagr: { from: 0, to: 2, series: 1 },
        callouts: [{ text: "c", category: 0, series: 2 }],
        variance: { actual: 1, reference: 2 },
        fillBetween: [1, 2],
      },
    });
    press("+ Row", 0, 1); // a new series after the header: index 0
    const d = exportConfig().decorations;
    expect(d?.cagr?.series).toBe(2);
    expect(d?.callouts?.[0].series).toBe(3);
    expect(d?.variance).toMatchObject({ actual: 2, reference: 3 });
    expect(d?.fillBetween).toEqual([2, 3]);
  });
  it("removing the series an arrow measures drops the arrow; a callout keeps its text", async () => {
    await bootPane();
    importConfig({
      ...two,
      data,
      decorations: {
        cagr: { from: 0, to: 2, series: 1 },
        callouts: [{ text: "c", category: 0, series: 1 }],
        fillBetween: [0, 1],
      },
    });
    press("− Row", 2, 1); // removes Q
    const d = exportConfig().decorations;
    expect(d?.cagr).toBeUndefined();
    expect(d?.fillBetween).toBeUndefined();
    expect(d?.callouts).toEqual([{ text: "c", category: 0 }]);
  });
});

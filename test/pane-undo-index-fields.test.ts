// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import type { ChartConfig } from "../src/core/types";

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
const ctrl = (k: string) =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));
const undo = () => ctrl("z");
const redo = () => ctrl("y");
const cagrBox = () =>
  [...document.querySelectorAll("#options div.wide")].find((l) => l.textContent?.includes("CAGR arrow"))!;
const tickCagr = () => {
  const cb = cagrBox().querySelector<HTMLInputElement>("input[type=checkbox]")!;
  cb.checked = true;
  cb.dispatchEvent(new Event("change", { bubbles: true }));
};
const cats = ["A", "B", "C", "D", "E", "F"];
const stacked = (decorations: ChartConfig["decorations"], extra: Partial<ChartConfig> = {}): Partial<ChartConfig> => ({
  kind: "stacked",
  width: 480,
  height: 300,
  data: {
    categories: cats,
    series: [
      { name: "S", values: [10, 12, 13, 15, 16, 18] },
      { name: "T", values: [1, 2, 3, 4, 5, 6] },
    ],
  },
  decorations,
  ...extra,
});

describe("undo of a column edit moves the CURRENT index fields back", () => {
  it("keeps a CAGR arrow ticked in the panel before the column insert", async () => {
    await bootPane();
    importConfig(stacked({ totals: true }));
    tickCagr();
    expect(exportConfig().decorations?.cagr).toBeTruthy();
    press("+ Column", 1, 3);
    expect(exportConfig().decorations?.cagr).toBeTruthy();
    undo();
    const out = exportConfig();
    expect(out.data.categories.length).toBe(6);
    expect(out.decorations?.cagr, "CAGR arrow was lost by undoing an unrelated column insert").toBeTruthy();
  });

  it("an arrow from 0 to 3 set after + Column survives undoing it, moved back to 0 to 2", async () => {
    await bootPane();
    importConfig(stacked({ totals: true }));
    press("+ Column", 1, 1); // new category at index 1
    tickCagr();
    const [from, to] = [...cagrBox().querySelectorAll<HTMLInputElement>("input:not([type=checkbox])")];
    from.value = "1";
    from.dispatchEvent(new Event("input", { bubbles: true }));
    to.value = "4"; // category 4 (index 3) of the 7-column grid
    to.dispatchEvent(new Event("input", { bubbles: true }));
    expect(exportConfig().decorations?.cagr).toMatchObject({ from: 0, to: 3 });
    undo();
    expect(
      exportConfig().decorations?.cagr,
      "undo restored a snapshot instead of shifting the live arrow",
    ).toMatchObject({
      from: 0,
      to: 2,
    });
    redo();
    expect(exportConfig().decorations?.cagr).toMatchObject({ from: 0, to: 3 });
  });
});

describe("undo of a keystroke that blanks a series row", () => {
  it("brings back the fillBetween the removal dropped, though the grid kept its shape", async () => {
    await bootPane();
    importConfig(stacked({ fillBetween: [0, 1] } as never, { kind: "line" }));
    expect(exportConfig().decorations?.fillBetween).toEqual([0, 1]);
    // Blank every cell of series T (row 2), one keystroke each: the last one turns the row into a separator.
    for (let c = 0; c <= 6; c++) {
      const i = cell(2, c);
      i.value = "";
      i.dispatchEvent(new Event("input", { bubbles: true }));
    }
    expect(exportConfig().decorations?.fillBetween, "dropped with the series").toBeUndefined();
    undo();
    expect(exportConfig().decorations?.fillBetween, "one undo of the blanking keystroke").toEqual([0, 1]);
    for (let n = 0; n < 6; n++) undo();
    const out = exportConfig();
    expect(out.data.series.length).toBe(2);
    expect(out.decorations?.fillBetween).toEqual([0, 1]);
    redo();
    expect(exportConfig().decorations?.fillBetween, "redo of the first keystroke leaves it alone").toEqual([0, 1]);
  });
});

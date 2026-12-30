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
const press = (label: string, r: number, c: number) => {
  cell(r, c).dispatchEvent(new Event("focus"));
  [...document.querySelectorAll<HTMLButtonElement>("#datasheet button")].find((b) => b.textContent === label)!.click();
};
const cagrLabel = () =>
  [...document.querySelectorAll("#options div.wide")].find((l) => l.textContent?.includes("CAGR arrow"))!;
const boxes = () => [...cagrLabel().querySelectorAll<HTMLInputElement>("input:not([type=checkbox])")];
const type = (el: HTMLInputElement, v: string) => {
  el.value = v;
  el.dispatchEvent(new Event("input", { bubbles: true }));
};
const stacked = (decorations: ChartConfig["decorations"]): Partial<ChartConfig> => ({
  kind: "stacked",
  width: 480,
  height: 300,
  data: {
    categories: ["A", "B", "C", "D", "E", "F"],
    series: [
      { name: "S", values: [10, 12, 13, 15, 16, 18] },
      { name: "T", values: [1, 2, 3, 4, 5, 6] },
    ],
  },
  decorations,
});

describe("the options panel follows a column edit", () => {
  it("the CAGR from/to boxes show the shifted indices", async () => {
    await bootPane();
    importConfig(stacked({ cagr: { from: 1, to: 4 } }));
    expect(boxes().map((b) => b.value)).toEqual(["2", "5"]);
    press("+ Column", 1, 1); // arrow 1->4 becomes 2->5; the boxes read 3 and 6
    expect(exportConfig().decorations?.cagr).toMatchObject({ from: 2, to: 5 });
    expect(
      boxes().map((b) => b.value),
      "the panel still shows the old indices",
    ).toEqual(["3", "6"]);
  });

  it("editing one end after a column edit does not write the other end back to its old index", async () => {
    await bootPane();
    importConfig(stacked({ cagr: { from: 1, to: 4 } }));
    press("+ Column", 1, 1);
    type(boxes()[1], "7"); // the user moves the END to category 7
    expect(exportConfig().decorations?.cagr?.from, "the start snapped back to its pre-shift box value").toBe(2);
  });

  it("an undo of the column edit puts the boxes back too", async () => {
    await bootPane();
    importConfig(stacked({ cagr: { from: 1, to: 4 } }));
    press("+ Column", 1, 1);
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true, cancelable: true }));
    expect(exportConfig().decorations?.cagr).toMatchObject({ from: 1, to: 4 });
    expect(boxes().map((b) => b.value)).toEqual(["2", "5"]);
  });
});

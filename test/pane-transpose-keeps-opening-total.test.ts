// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import type { ChartConfig } from "../src/core/types";

// ⇄ Transpose twice gives back exactly what there was, an opening total's mark included, and the swapped sheet in between
// carries no mark: its first column is not an opening total.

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
const btn = (label: string) =>
  [...document.querySelectorAll<HTMLButtonElement>("#datasheet button")].find((b) => b.textContent === label)!;
const key = (k: string) =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));
const wf = (totalIndices: number[], values: (number | null)[]): Partial<ChartConfig> => ({
  kind: "waterfall",
  width: 480,
  height: 300,
  waterfall: { totalIndices },
  data: { categories: ["Open", "A", "B", "Close"], series: [{ name: "EBITDA", values }] },
});

describe("a waterfall's opening-total mark across a transpose", () => {
  it("[0, 3] with a value in the first column comes back whole after two transposes", async () => {
    await bootPane();
    importConfig(wf([0, 3], [100, 30, -20, null]));
    btn("⇄ Transpose").click();
    btn("⇄ Transpose").click();
    const back = exportConfig();
    expect(back.waterfall?.totalIndices).toEqual([0, 3]);
    expect(back.data.series[0].values).toEqual([100, 30, -20, 0]); // the "e" of the closing total reads as 0
  });

  it("the swapped sheet has no opening total of its own", async () => {
    await bootPane();
    importConfig(wf([0], [100, 30, -20, 5]));
    btn("⇄ Transpose").click();
    expect(exportConfig().waterfall?.totalIndices).toEqual([]);
    btn("⇄ Transpose").click();
    expect(exportConfig().waterfall?.totalIndices).toEqual([0]);
  });

  it("undo of the second transpose leaves the swapped sheet without a mark, and redo gives it back", async () => {
    await bootPane();
    importConfig(wf([0], [100, 30, -20, 5]));
    btn("⇄ Transpose").click();
    btn("⇄ Transpose").click();
    key("z");
    expect(exportConfig().waterfall?.totalIndices).toEqual([]);
    key("y");
    expect(exportConfig().waterfall?.totalIndices).toEqual([0]);
  });

  it("is not given back to a first column the swapped sheet no longer starts with", async () => {
    await bootPane();
    importConfig(wf([0], [100, 30, -20, 5]));
    btn("⇄ Transpose").click();
    // + Row at the top of the swapped sheet: the series that carried the mark is not the first row any more.
    document
      .querySelector<HTMLInputElement>('#datasheet input[data-row="0"][data-col="1"]')!
      .dispatchEvent(new Event("focus"));
    btn("+ Row").click();
    btn("⇄ Transpose").click();
    expect(exportConfig().waterfall?.totalIndices).toEqual([]);
  });
});

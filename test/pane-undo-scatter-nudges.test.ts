// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import type { ChartConfig } from "../src/core/types";

// A scatter label is numbered among the points that have both an X and a Y. The grid splices its cells and THEN reports the
// column edit, so the numbering has to come from what the change carries, not from the sheet as it is when it is heard.
// Driven through the booted pane, with its own buttons and keys, in the order the pane uses.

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
const key = (k: string) =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));
const keys = () => Object.keys(exportConfig().labelOffsets ?? {}).sort();
const nudge = { dx: 7, dy: -3 };

const scatter = (xs: (number | null)[], ys: (number | null)[], at: string): Partial<ChartConfig> => ({
  kind: "scatter",
  width: 480,
  height: 300,
  data: {
    categories: ["A", "B", "C", "D", "E"],
    series: [
      { name: "X", values: xs },
      { name: "Y", values: ys },
    ],
  },
  labelOffsets: { [at]: nudge },
});
const full = [1, 2, 3, 4, 5];

describe("scatter point nudges follow their point through a column edit, undo and redo", () => {
  it("a blank X before the nudged point: removing the blank column leaves the nudge on its point", async () => {
    await bootPane();
    importConfig(scatter([1, null, 3, 4, 5], full, "label-2")); // points A C D E: label-2 is D
    press("− Column", 1, 2); // B, which is no point
    expect(keys()).toEqual(["label-2"]);
    key("z");
    expect(keys()).toEqual(["label-2"]);
    key("y");
    expect(keys()).toEqual(["label-2"]);
  });

  it("a blank Y before the nudged point: removing the point's column moves the nudge down one", async () => {
    await bootPane();
    importConfig(scatter(full, [1, 2, null, 4, 5], "label-2")); // points A B D E: label-2 is D
    press("− Column", 1, 2); // B, a point
    expect(keys()).toEqual(["label-1"]); // A D E: D is the second
    key("z");
    expect(keys()).toEqual(["label-2"]);
    key("y");
    expect(keys()).toEqual(["label-1"]);
  });

  it("the nudge of the removed point goes, and comes back with undo", async () => {
    await bootPane();
    importConfig(scatter(full, [1, 2, null, 4, 5], "label-1")); // B
    press("− Column", 1, 2);
    expect(keys()).toEqual([]);
    key("z");
    expect(keys()).toEqual(["label-1"]);
    key("y");
    expect(keys()).toEqual([]);
  });

  it("a column added before the nudged point adds no point, so the nudge stays; so after undo and redo", async () => {
    await bootPane();
    importConfig(scatter([1, null, 3, 4, 5], full, "label-2"));
    press("+ Column", 1, 1);
    expect(keys()).toEqual(["label-2"]);
    key("z");
    expect(keys()).toEqual(["label-2"]);
    key("y");
    expect(keys()).toEqual(["label-2"]);
  });

  it("a bubble chart is numbered the same way", async () => {
    await bootPane();
    const cfg = scatter(full, [1, null, 3, 4, 5], "label-3"); // points A C D E: label-3 is E
    cfg.kind = "bubble";
    cfg.data!.series.push({ name: "Size", values: [1, 1, 1, 1, 1] });
    importConfig(cfg);
    press("− Column", 1, 1); // A, a point
    expect(keys()).toEqual(["label-2"]);
    key("z");
    expect(keys()).toEqual(["label-3"]);
  });
});

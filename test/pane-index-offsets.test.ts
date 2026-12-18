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
const ctrlZ = () =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true, cancelable: true }));
const cats = ["A", "B", "C", "D"];
const stacked = (extra: Partial<ChartConfig>): Partial<ChartConfig> => ({
  kind: "stacked",
  width: 480,
  height: 300,
  data: {
    categories: cats,
    series: [
      { name: "S", values: [10, 12, 13, 15] },
      { name: "T", values: [1, 2, 3, 4] },
    ],
  },
  ...extra,
});
const butterfly = (split: number): Partial<ChartConfig> => ({
  kind: "butterfly",
  width: 480,
  height: 300,
  data: {
    categories: ["A", "B", "C"],
    series: [
      { name: "L1", values: [1, 2, 3] },
      { name: "L2", values: [1, 2, 3] },
      { name: "R1", values: [3, 2, 1] },
    ],
  },
  butterfly: { split },
});
const offsetKeys = () => Object.keys(exportConfig().labelOffsets ?? {}).sort();
const nudge = { dx: 5, dy: -8 };

describe("label nudges follow the column they sit on", () => {
  it("a nudge on category 1's label moves to category 2 when a column is added before it", async () => {
    await bootPane();
    importConfig(stacked({ decorations: { seriesLabels: true } as never, labelOffsets: { "label-0-1": nudge } }));
    expect(offsetKeys()).toEqual(["label-0-1"]);
    press("+ Column", 1, 1); // new category at index 1: old category 1 is now 2
    expect(exportConfig().data.categories[2]).toBe("B");
    expect(offsetKeys()).toEqual(["label-0-2"]);
    expect(exportConfig().labelOffsets?.["label-0-2"]).toEqual(nudge);
  });

  it("a nudge on the removed column is dropped and later ones move down", async () => {
    await bootPane();
    importConfig(
      stacked({ labelOffsets: { "label-0-1": nudge, "label-1-2": nudge, "label-0-3": nudge, "category-2": nudge } }),
    );
    press("− Column", 1, 2); // removes category index 1
    expect(offsetKeys()).toEqual(["category-1", "label-0-2", "label-1-1"]);
  });

  it("a series insert moves series-keyed nudges and leaves category-only ones", async () => {
    await bootPane();
    importConfig(stacked({ labelOffsets: { "label-1-2": nudge, "total-2": nudge, "legend-1": nudge } }));
    press("+ Row", 1, 1); // new series at index 1
    expect(offsetKeys()).toEqual(["label-2-2", "legend-2", "total-2"]);
  });

  it("an unrecognised key is left alone, and Ctrl+Z moves the nudge back", async () => {
    await bootPane();
    importConfig(stacked({ labelOffsets: { "cagr-label": nudge, "label-0-2": nudge } }));
    press("+ Column", 1, 1);
    expect(offsetKeys()).toEqual(["cagr-label", "label-0-3"]);
    ctrlZ();
    expect(offsetKeys()).toEqual(["cagr-label", "label-0-2"]);
  });
});

describe("butterfly.split is a series count and follows a series edit", () => {
  it("adding a series on the left flank moves split", async () => {
    await bootPane();
    importConfig(butterfly(2));
    press("+ Row", 1, 1); // new series after L1: the left flank gains one
    const out = exportConfig();
    expect(out.data.series.length).toBe(4);
    expect(out.butterfly?.split, "R1 must stay alone on the right flank").toBe(3);
  });

  it("removing a series on the left flank lowers split; one on the right leaves it", async () => {
    await bootPane();
    importConfig(butterfly(2));
    press("− Row", 1, 1); // removes L1
    expect(exportConfig().butterfly?.split).toBe(1);
    ctrlZ();
    expect(exportConfig().butterfly?.split).toBe(2);
    press("− Row", 3, 1); // removes R1
    expect(exportConfig().butterfly?.split).toBe(2);
  });
});

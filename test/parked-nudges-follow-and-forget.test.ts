// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import type { ChartConfig } from "../src/core/types";

// A scatter point whose X is cleared parks its nudge by column until it is a point again. Two faults of that map: a
// column edit moved its entries one by one, so a moved entry landed on a neighbour not yet moved; and it outlived the
// chart, so the next chart's point took the old one's nudge. Driven through the booted pane, as the pane uses it.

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
const type = (r: number, c: number, text: string) => {
  const el = cell(r, c);
  el.dispatchEvent(new Event("focus"));
  el.value = text;
  el.dispatchEvent(new Event("input", { bubbles: true }));
};
const key = (k: string) =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));
const offsets = () => exportConfig().labelOffsets ?? {};
const nudge = { dx: 7, dy: -3 };
const other = { dx: -5, dy: 2 };

const scatter = (n: number, labelOffsets?: Record<string, unknown>): Partial<ChartConfig> => ({
  kind: "scatter",
  width: 480,
  height: 300,
  data: {
    categories: "ABCDEF".slice(0, n).split(""),
    series: [
      { name: "X", values: Array.from({ length: n }, (_, i) => i + 1) },
      { name: "Y", values: Array.from({ length: n }, (_, i) => i + 1) },
    ],
  },
  ...(labelOffsets ? { labelOffsets: labelOffsets as never } : {}),
});

describe("parked scatter nudges", () => {
  it("a column added in front moves every parked nudge, none lands on another", async () => {
    await bootPane();
    importConfig(scatter(6, { "label-4": nudge, "label-5": other })); // E and F
    type(1, 5, ""); // E: no point
    type(1, 6, ""); // F: no point
    press("+ Column", 1, 1); // after A: E and F are columns 6 and 7 now
    type(1, 6, "5");
    type(1, 7, "6");
    expect(offsets()).toEqual({ "label-4": nudge, "label-5": other });
  });

  it("a column removed in front moves a parked nudge down onto the one it passes", async () => {
    await bootPane();
    importConfig(scatter(6, { "label-4": nudge, "label-5": other }));
    type(1, 6, ""); // F first
    type(1, 5, ""); // then E
    press("− Column", 1, 5); // E's column goes with its nudge; F is column 5
    type(1, 5, "6");
    expect(offsets()).toEqual({ "label-4": other }); // A B C D F: F is the fifth point
  });

  it("another chart does not inherit a nudge parked by the last one", async () => {
    await bootPane();
    importConfig(scatter(4, { "label-2": nudge }));
    type(1, 3, ""); // C: no point, its nudge is parked
    importConfig(scatter(4));
    type(1, 3, "");
    type(1, 3, "3");
    expect(offsets()).toEqual({});
  });

  it("undoing the swap brings the first chart back with its parked nudge", async () => {
    await bootPane();
    importConfig(scatter(4, { "label-2": nudge }));
    type(1, 3, "");
    importConfig(scatter(4));
    key("z"); // the first chart again, its X still blank
    type(1, 3, "3");
    expect(offsets()).toEqual({ "label-2": nudge });
  });
});

describe("parked scatter nudges and undo", () => {
  for (const [name, label] of [
    ["removing the column", "− Column"],
    ["transposing", "⇄ Transpose"],
  ] as const) {
    for (const redo of [false, true]) {
      it(`undoing ${name}${redo ? " after a redo" : ""} brings the parked nudge back`, async () => {
        await bootPane();
        importConfig(scatter(4, { "label-2": nudge }));
        type(1, 3, ""); // C: no point, its nudge is parked
        press(label, 1, 3);
        key("z");
        if (redo) {
          key("y");
          key("z");
        }
        type(1, 3, "3");
        expect(offsets()).toEqual({ "label-2": nudge });
      });
    }
  }
});

describe("an undone ⇄ Transpose of a square sheet", () => {
  // Its grid keeps its shape, so the undo took it for a typed value and left what the transpose had reset.
  it("brings the parked nudge back", async () => {
    await bootPane();
    const cfg = scatter(3, { "label-2": nudge });
    cfg.data!.series.push({ name: "Size", values: [1, 2, 3] });
    importConfig({ ...cfg, kind: "bubble" });
    type(1, 3, "");
    press("⇄ Transpose", 1, 3);
    key("z");
    type(1, 3, "3");
    expect(offsets()).toEqual({ "label-2": nudge });
  });
});

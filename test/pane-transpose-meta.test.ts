// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import type { ChartConfig } from "../src/core/types";
import { transposeSideChannels } from "../src/taskpane/transpose-meta";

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
const transpose = () => btn("⇄ Transpose").click();
const undo = () =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true, cancelable: true }));

describe("⇄ Transpose carries what the sheet cannot", () => {
  it("twice keeps the fractional Gantt days", async () => {
    await bootPane();
    importConfig({
      kind: "gantt",
      data: {
        categories: ["Design", "Build", "Ship"],
        series: [
          { name: "Start", values: [19723.5, 19730.25, 19740.75] },
          { name: "End", values: [19729.75, 19739, 19750.5] },
        ],
        dates: true,
      },
    });
    transpose();
    transpose();
    expect(exportConfig().data.series.map((s) => s.values)).toEqual([
      [19723.5, 19730.25, 19740.75],
      [19729.75, 19739, 19750.5],
    ]);
  });
  it("twice keeps series colours, combo types and per-point colours; once swaps the per-point ones with the cells", async () => {
    await bootPane();
    const data = {
      categories: ["x", "y", "z"],
      series: [
        {
          name: "A",
          values: [1, 2, 3],
          color: "#ff0000",
          type: "line" as const,
          colors: ["#111111", null, "#333333"] as never,
        },
        { name: "B", values: [4, 5, 6], color: "#00ff00" },
      ],
    };
    importConfig({ kind: "combo", width: 400, height: 300, data });
    transpose();
    const once = exportConfig().data;
    expect(once.categories).toEqual(["A", "B"]);
    expect(once.series.map((s) => s.name)).toEqual(["x", "y", "z"]);
    // A's point colour for category x is now series x's colour for category A.
    expect(once.series[0].colors?.[0]).toBe("#111111");
    expect(once.series[2].colors?.[0]).toBe("#333333");
    expect(once.series[1].colors?.[0] ?? null).toBeNull();
    transpose();
    const twice = exportConfig().data;
    expect(twice.series.map((s) => [s.name, s.color, s.type])).toEqual([
      ["A", "#ff0000", "line"],
      ["B", "#00ff00", undefined],
    ]);
    expect(twice.series[0].colors).toEqual(["#111111", null, "#333333"]);
  });
  it("undo of a transpose brings the colours back too", async () => {
    await bootPane();
    importConfig({
      kind: "stacked",
      width: 400,
      height: 300,
      data: { categories: ["x", "y"], series: [{ name: "A", values: [1, 2], color: "#ff0000" }] },
    });
    transpose();
    undo();
    expect(exportConfig().data.series[0].color).toBe("#ff0000");
  });
});

describe("transposeSideChannels", () => {
  it("is its own inverse", () => {
    const colors = ["#a", undefined, "#c"];
    const metas = [
      { type: "line" as const, colors: ["#1", null], days: [null, 5.5] },
      undefined,
      { pattern: "hatch" as never, scenario: "plan" as never },
    ];
    const t = transposeSideChannels(colors, metas, 3, 2);
    expect(t.seriesMeta).toHaveLength(2);
    const back = transposeSideChannels(t.seriesColors, t.seriesMeta, 2, 3);
    expect(back.seriesColors).toEqual(colors);
    expect(back.seriesMeta[0]).toMatchObject({ type: "line", colors: ["#1", null], days: [null, 5.5] });
    expect(back.seriesMeta[1]).toBeUndefined();
    expect(back.seriesMeta[2]).toMatchObject({ pattern: "hatch", scenario: "plan" });
  });
});

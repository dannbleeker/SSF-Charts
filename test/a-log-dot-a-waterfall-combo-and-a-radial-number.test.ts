/** A log dot, a waterfall combo's line series, a callout over a lifted number, sideways cell colours and radial numbers. */
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

type Node = { name?: string; text?: string; color?: string; x: number; y: number; w: number; h: number };
const nodes = (cfg: unknown) => buildChart(cfg as ChartConfig).nodes as unknown as Node[];
const named = (cfg: unknown, name: string) => nodes(cfg).find((n) => n.name === name);
const data = (categories: string[], ...series: object[]) => ({ categories, series });
const base = { width: 640, height: 360 };

describe("a dot on a log scale", () => {
  it("is not drawn for zero or less, nor its connector", () => {
    const cfg = {
      ...base,
      kind: "clustered",
      logScale: true,
      data: data(["a", "b", "c"], { name: "x", values: [100, 0, -50] }, { name: "y", values: [1000, 500, 200] }),
      decorations: { barStyle: "range" },
    };
    expect(named(cfg, "seg-0-0")).toBeDefined();
    for (const gone of ["seg-0-1", "seg-0-2", "range-1", "range-2"]) expect(named(cfg, gone), gone).toBeUndefined();
  });
});

describe("a combo over waterfall columns", () => {
  it("reads the line's own numbers for an arrow set to it", () => {
    const cfg = {
      ...base,
      kind: "combo",
      combo: { columns: "waterfall" },
      data: data(
        ["a", "b", "c", "d"],
        { name: "x", values: [10, 20, 30, 40] },
        { name: "y", values: [5, 6, 7, 8] },
        { name: "L", values: [12, 44, 16, 58], type: "line" },
      ),
      decorations: { difference: { from: 0, to: 3, series: 2, percent: false } },
    };
    expect(named(cfg, "diff-label")?.text).toBe("+46");
  });
});

describe("a callout over its own lifted number", () => {
  it("stands where it did, straight over the number", () => {
    const cfg = {
      width: 673,
      height: 451,
      kind: "line",
      data: data(
        ["c0", "c1", "c2"],
        { name: "Alpha", values: [71000, 66000, 46000] },
        {
          name: "Beta",
          values: [32000, 83000, 99000],
        },
      ),
      decorations: { segmentLabels: true, callouts: [{ text: "Launch", category: 1 }] },
    };
    const box = named(cfg, "callout-box-0")!;
    const number = named(cfg, "label-1-1")!;
    expect(Math.abs(box.x + box.w / 2 - (number.x + number.w / 2))).toBeLessThan(10);
  });
});

describe("a horizontal line chart", () => {
  it("keeps every number when a cell is coloured", () => {
    const cfg = (colors?: (string | null)[]) => ({
      width: 701,
      height: 415,
      kind: "line",
      horizontal: true,
      style: { fontSize: 9 },
      data: data(
        ["c0", "c1", "c2", "c3", "c4", "c5"],
        { name: "Alpha", values: [100, 100, 4300, 4100, 5100, 9400], colors },
        { name: "Beta", values: [3100, 3900, 4400, 8100, 1300, 3800] },
        { name: "Gamma", values: [400, 4800, 1100, 9400, 2700, 2800] },
      ),
      decorations: { segmentLabels: true },
    });
    const texts = (c: unknown) =>
      nodes(c)
        .filter((n) => /^label-/.test(n.name ?? ""))
        .map((n) => n.name);
    expect(texts(cfg(["#c00000", null, null, null, null, null]))).toEqual(texts(cfg()));
  });
});

describe("radial bars", () => {
  it("keep the outer ring's number off the name over it", () => {
    const months = [
      "January",
      "February",
      "March",
      "April",
      "May",
      "June",
      "July",
      "August",
      "September",
      "October",
      "November",
      "December",
    ];
    const cfg = {
      width: 480,
      height: 300,
      kind: "radar",
      radar: { bars: true },
      style: { fontSize: 10 },
      data: data(months, { name: "s", values: months.map((_, i) => 4_000_000 + i * 450_000) }),
    };
    const all = nodes(cfg);
    const jan = all.find((n) => n.name === "category-0")!;
    for (const t of all.filter((n) => /^tick-\d+$/.test(n.name ?? "")))
      expect(t.y >= jan.y + jan.h * 0.8 || t.y + t.h <= jan.y, t.text).toBe(true);
  });
});

describe("a pale cell colour on independent line axes", () => {
  it("leaves the number its series colour", () => {
    const cfg = {
      ...base,
      kind: "combo",
      combo: { lineAxes: "independent" },
      data: data(
        ["a", "b", "c"],
        { name: "x", values: [1, 2, 3] },
        {
          name: "L",
          values: [5, 6, 7],
          type: "line",
          colors: ["#ffff99"],
        },
      ),
    };
    expect(named(cfg, "combo-label-0-0")?.color).toBe(named(cfg, "combo-label-0-1")?.color);
  });
});

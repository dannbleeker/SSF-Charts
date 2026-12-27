import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf, sharedInk } from "./helpers/label-ink";

/**
 * The growth caption flipped below its arrow looking only for clear text, so with a callout taking the places
 * above it came to rest on its own arrow (a Mekko, a 100% stack) or a column further down.
 */
const withCallout = (kind: string, w: number, h: number) => {
  const base = sampleConfig(kind as never) as ChartConfig;
  return {
    ...base,
    width: w,
    height: h,
    decorations: { ...base.decorations, cagr: { from: 0, to: 2 }, callouts: [{ text: "Peak here", category: 1 }] },
  } as ChartConfig;
};
const crosses = (l: LineNode, b: { x0: number; y0: number; x1: number; y1: number }) => {
  for (let i = 0; i <= 400; i++) {
    const t = i / 400;
    const x = l.x1 + (l.x2 - l.x1) * t;
    const y = l.y1 + (l.y2 - l.y1) * t;
    if (x > b.x0 && x < b.x1 && y > b.y0 && y < b.y1) return true;
  }
  return false;
};

describe("the growth caption and its own arrow", () => {
  for (const [kind, w, h] of [
    ["mekko", 480, 300],
    ["stacked100", 320, 200],
    ["stacked", 320, 200],
  ] as const)
    it(`stays off the arrow with a callout: ${kind} ${w}x${h}`, () => {
      const s = buildChart(withCallout(kind, w, h));
      const arrow = s.nodes.find((n) => n.name === "cagr-line") as LineNode;
      const cap = inkOf(s.nodes.find((n) => n.name === "cagr-label") as TextNode);
      expect(crosses(arrow, cap)).toBe(false);
    });
});

describe("the growth caption of a titled Mekko that also has a difference caption", () => {
  for (const [w, h] of [
    [480, 300],
    [320, 200],
  ])
    it(`is not shrunk below the chart font, ${w}x${h}`, () => {
      const base = sampleConfig("mekko") as ChartConfig;
      const cfg = {
        ...base,
        width: w,
        height: h,
        decorations: { ...base.decorations, cagr: { from: 0, to: 2 }, difference: { from: 0, to: 2 } },
      } as ChartConfig;
      const s = buildChart(cfg);
      expect((s.nodes.find((n) => n.name === "cagr-label") as TextNode).fontSize).toBeGreaterThanOrEqual(10);
    });
});

describe("the growth caption flipped below its arrow", () => {
  it("may stand a little further under it, where that is the only place clear of the value line's label", () => {
    const base = sampleConfig("stacked") as ChartConfig;
    const cfg = {
      ...base,
      width: 160,
      height: 120,
      data: {
        categories: ["A", "B", "C", "D", "E", "F", "G", "H"],
        series: [{ name: "Rev", values: [50, 50, 50, 50, 50, 50, 50, 50] }],
      },
      decorations: { ...base.decorations, totals: true, cagr: { from: 0, to: 3 }, valueLines: [{ mode: "mean" }] },
    } as ChartConfig;
    delete (cfg as { title?: string }).title;
    const s = buildChart(cfg);
    const cap = s.nodes.find((n) => n.name === "cagr-label") as TextNode;
    const label = s.nodes.find((n) => n.name === "value-line-label-0") as TextNode;
    expect(sharedInk(cap, label)).toBeLessThanOrEqual(1);
  });
});

describe("the growth caption of a small chart that also has a difference arrow", () => {
  for (const [width, height, fontSize] of [
    [320, 200, 12],
    [320, 200, 14],
    [240, 160, 12],
  ])
    it(`stays off its arrow at the top of the canvas, ${width}x${height} at ${fontSize} pt`, () => {
      const s = buildChart({
        kind: "stacked",
        width,
        height,
        style: { fontSize },
        data: {
          categories: ["2022", "2023", "2024", "2025"],
          series: [
            { name: "A", values: [34, 40, 47, 56] },
            { name: "B", values: [22, 26, 31, 35] },
          ],
        },
        decorations: { segmentLabels: true, totals: true, cagr: { from: 0, to: 3 }, difference: { from: 0, to: 3 } },
      } as ChartConfig);
      const arrow = s.nodes.find((n) => n.name === "cagr-line") as LineNode;
      const cap = inkOf(s.nodes.find((n) => n.name === "cagr-label") as TextNode);
      expect(crosses(arrow, cap)).toBe(false);
    });
});

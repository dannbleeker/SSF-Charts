import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode, Scene, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * The difference caption is bold, and bold glyphs draw wider than `textWidth` says: a short "+9%" reaches a fifth
 * past it (Segoe UI Bold, measured from the text's origin). The settling step measured it without that allowance: "+9%"
 * stood on the chart's right edge and its "%" was cut, "%" of "+37%" stood on the corner of the 2024 column. (The flip
 * in decor.ts has its own test: difference-caption-flips-with-the-bold-allowance.)
 */
const BOLD = 1.2;
const years = ["2018", "2019", "2020", "2021", "2022", "2023", "2024"];
const growth = (w: number, h: number, fs: number): ChartConfig => ({
  kind: "clustered",
  width: w,
  height: h,
  style: { fontSize: fs },
  data: { categories: years, series: [{ name: "Revenue", values: [310, 342, 298, 365, 420, 468, 515] }] },
  decorations: {
    valueAxis: true,
    categoryAxis: true,
    segmentLabels: true,
    difference: { from: 1, to: 5 },
    cagr: { from: 1, to: 5 },
  },
});
const bridge = (w: number, h: number, fs: number): ChartConfig => ({
  kind: "waterfall",
  width: w,
  height: h,
  style: { fontSize: fs },
  title: "Gross profit bridge",
  valueAxisTitle: "USDm",
  data: {
    categories: ["FY24", "Volume", "Of which: EMEA", "Of which: APAC", "Of which: AMER", "Price", "", "Cost", "FY25"],
    series: [{ name: "GP", values: [800, 90, 30, 25, 35, 40, 0, -60, 0] }],
  },
  waterfall: { totalIndices: [0, 8], spacerIndices: [6], detailGroups: [{ of: 1, indices: [2, 3, 4] }] },
  decorations: { segmentLabels: true, valueAxis: true, categoryAxis: true, difference: { from: 0, to: 8 } },
});
const caption = (s: Scene) => s.nodes.find((n): n is TextNode => n.name === "diff-label")!;
/** The caption's ink with the bold allowance: from its left edge, a bold width wide. */
const boldInk = (s: Scene) => {
  const c = inkOf(caption(s));
  return { ...c, x1: c.x0 + (c.x1 - c.x0) * BOLD };
};

describe("the difference caption allows for its bold ink", () => {
  for (const [w, h, fs] of [
    [640, 360, 14],
    [480, 300, 12],
  ] as const)
    it(`stands clear of the columns: clustered ${w}x${h} at ${fs}`, () => {
      const s = buildChart(growth(w, h, fs));
      const c = boldInk(s);
      for (const n of s.nodes) {
        if (n.kind !== "rect" || !/^seg-/.test(n.name ?? "")) continue;
        const r: RectNode = n;
        const ow = Math.min(c.x1, r.x + r.w) - Math.max(c.x0, r.x);
        const oh = Math.min(c.y1, r.y + r.h) - Math.max(c.y0, r.y);
        expect(ow > 0.5 && oh > 0.5, `caption on ${r.name}`).toBe(false);
      }
    });

  for (const [w, h, fs] of [
    [480, 300, 12],
    [640, 360, 14],
  ] as const)
    it(`is not cut by the right edge: waterfall ${w}x${h} at ${fs}`, () => {
      const s = buildChart(bridge(w, h, fs));
      expect(boldInk(s).x1).toBeLessThanOrEqual(w);
    });
});

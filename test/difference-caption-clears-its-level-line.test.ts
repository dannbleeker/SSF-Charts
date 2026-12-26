import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { LineNode, Scene, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * The difference arrow's dashed level line runs from its first column to the arrow. A short arrow leaves its caption
 * only the spots beside the arrow's own height, and the caption took one on the level line: "-18%" with the dashes
 * through its digits. The level lines are among the things the caption keeps off, up to the arrow (the 4pt stub past
 * it is where the caption's own side begins).
 */
const names = [
  "FY24 EBIT",
  "Volume",
  "Price",
  "Mix",
  "FX",
  "Raw materials",
  "Freight",
  "Wages",
  "Marketing",
  "One-offs",
  "FY25 EBIT",
];
const ebit = (w: number, h: number, fs: number): ChartConfig => ({
  kind: "waterfall",
  width: w,
  height: h,
  style: { fontSize: fs },
  title: "EBIT bridge",
  valueAxisTitle: "EURm",
  data: {
    categories: names,
    series: [
      { name: "EBIT", values: [412, 38, 52, -14, -27, -61, -18, -33, -22, 9, 0] },
      { name: "Target", values: [null, null, null, null, null, null, null, null, null, null, 340] },
    ],
  },
  waterfall: { totalIndices: [0, 10] },
  decorations: { segmentLabels: true, valueAxis: true, categoryAxis: true, difference: { from: 0, to: 10 } },
});
const years = ["2018", "2019", "2020", "2021", "2022", "2023", "2024"];
const flat = [300, 305, 298, 302, 299, 303, 300];
const clustered = (values: number[], w: number, h: number, fs: number, from: number, to: number): ChartConfig => ({
  kind: "clustered",
  width: w,
  height: h,
  style: { fontSize: fs },
  data: {
    categories: years,
    series: [
      { name: "A", values },
      { name: "B", values: values.map((v) => v * 0.6) },
    ],
  },
  decorations: { valueAxis: true, categoryAxis: true, segmentLabels: true, difference: { from, to } },
});

/** How far the dashes (up to the arrow) run through the caption's ink, in points; 0 where they miss it. */
const levelThroughCaption = (s: Scene): number => {
  const cap = s.nodes.find((n): n is TextNode => n.name === "diff-label")!;
  const arrow = s.nodes.find((n): n is LineNode => n.name === "diff-line")!;
  const ink = inkOf(cap);
  let worst = 0;
  for (const n of s.nodes) {
    if (n.kind !== "line" || !/^diff-level(-to)?$/.test(n.name ?? "")) continue;
    if (n.y1 < ink.y0 || n.y1 > ink.y1) continue;
    const over = Math.min(n.x2, arrow.x1, ink.x1) - Math.max(n.x1, ink.x0);
    worst = Math.max(worst, over);
  }
  return worst;
};

describe("the difference caption keeps off its own level line", () => {
  const cases: [string, ChartConfig][] = [
    ["EBIT bridge 640x360 at 14", ebit(640, 360, 14)],
    ["EBIT bridge 480x300 at 12", ebit(480, 300, 12)],
    ["EBIT bridge 320x200 at 10", ebit(320, 200, 10)],
    ["EBIT bridge 960x540 at 18", ebit(960, 540, 18)],
    ["clustered, short arrow down", clustered(flat, 320, 200, 10, 1, 2)],
    ["clustered, short arrow up", clustered(flat, 480, 300, 12, 0, 1)],
    ["clustered, arrow back to an earlier column", clustered(flat, 960, 540, 18, 3, 2)],
    ["clustered, short arrow up, caption clear", clustered([310, 342, 298, 365, 420, 468, 515], 480, 300, 12, 1, 2)],
  ];
  for (const [name, cfg] of cases)
    it(`${name}: no dashes through the digits, still beside the arrow and on the canvas`, () => {
      const s = buildChart(cfg);
      const cap = s.nodes.find((n): n is TextNode => n.name === "diff-label")!;
      const arrow = s.nodes.find((n): n is LineNode => n.name === "diff-line")!;
      expect(levelThroughCaption(s)).toBeLessThan(0.5);
      const ink = inkOf(cap);
      // Near the arrow: within two caption widths of it and within three lines of its ends.
      const reach = 2 * (ink.x1 - ink.x0) + 6;
      expect(ink.x0).toBeGreaterThan(arrow.x1 - reach);
      expect(ink.x1).toBeLessThan(arrow.x1 + reach);
      const lo = Math.min(arrow.y1, arrow.y2) - 3 * cap.fontSize;
      const hi = Math.max(arrow.y1, arrow.y2) + 3 * cap.fontSize;
      expect(ink.y0).toBeGreaterThan(lo);
      expect(ink.y1).toBeLessThan(hi);
      expect(ink.x0).toBeGreaterThanOrEqual(0);
      expect(ink.x1).toBeLessThanOrEqual(cfg.width);
      expect(ink.y0).toBeGreaterThanOrEqual(0);
      expect(ink.y1).toBeLessThanOrEqual(cfg.height);
    });
});

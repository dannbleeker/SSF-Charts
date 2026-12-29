import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * The strip past the plot that holds the difference arrow, its caption and then the series names is taken only
 * where the arrow is drawn, the chart can afford it and the caption fits it: not on a small chart (it would eat
 * the plot), not where the arrow's end is blank or its two ends are one category, not with no series names.
 */
const line = (
  extra: Partial<ChartConfig> = {},
  diff: { from: number; to: number; percent?: boolean } = { from: 3, to: 4 },
) =>
  ({
    kind: "line",
    width: 480,
    height: 300,
    data: {
      categories: ["A", "B", "C", "D", "E"],
      series: [
        { name: "Brand A", values: [48, 52, 55, 61, 66] },
        { name: "Brand B", values: [40, 42, 41, 45, 49] },
      ],
    },
    decorations: { seriesLabels: true, valueAxis: true, difference: diff },
    ...extra,
  }) as ChartConfig;
const plotWidth = (cfg: ChartConfig) => {
  const b = buildChart(cfg).nodes.find((n) => n.name === "baseline") as LineNode;
  return b.x2 - b.x1;
};
/** The same chart with its arrow at an earlier category: the strip with no lead. */
const noLead = (cfg: ChartConfig) =>
  plotWidth({ ...cfg, decorations: { ...cfg.decorations, difference: { from: 0, to: 1 } } } as ChartConfig);

describe("the lead the difference arrow takes", () => {
  it("is taken where the arrow is drawn at the last category", () => {
    const cfg = line();
    expect(plotWidth(cfg)).toBeLessThan(noLead(cfg) - 1);
  });
  it("is only the arrow's own part on a small chart, and the arrow then meets no series name", () => {
    for (const [w, h] of [
      [160, 120],
      [200, 140],
    ]) {
      const cfg = line({ width: w, height: h });
      const taken = noLead(cfg) - plotWidth(cfg);
      // What stands free right of the last point already counts towards it.
      expect(taken).toBeGreaterThanOrEqual(0);
      expect(taken).toBeLessThan(20);
      const s = buildChart(cfg);
      const head = s.nodes.find((n) => n.name === "diff-head") as { x: number; y: number; size: number };
      const names = s.nodes.filter((n): n is TextNode => n.kind === "text" && /^series-label-/.test(n.name ?? ""));
      for (const t of names) {
        const ink = inkOf(t);
        const struck =
          head.x + head.size > ink.x0 &&
          head.x - head.size < ink.x1 &&
          head.y + head.size > ink.y0 &&
          head.y - head.size < ink.y1;
        expect(struck, t.text).toBe(false);
      }
    }
  });
  it("is not taken when the last value is blank", () => {
    const cfg = line({
      data: {
        categories: ["A", "B", "C", "D", "E"],
        series: [
          { name: "Brand A", values: [48, 52, 55, 61, null] },
          { name: "Brand B", values: [40, 42, 41, 45, null] },
        ],
      },
    });
    expect(plotWidth(cfg)).toBeCloseTo(noLead(cfg), 6);
  });
  it("is not taken when both ends are one category", () => {
    const cfg = line({}, { from: 4, to: 4 });
    expect(plotWidth(cfg)).toBeCloseTo(noLead(cfg), 6);
  });
  it("is not taken when no series has a name", () => {
    const cfg = line({
      data: { categories: ["A", "B", "C", "D", "E"], series: [{ name: "", values: [48, 52, 55, 61, 66] }] },
    });
    expect(plotWidth(cfg)).toBeCloseTo(noLead(cfg), 6);
  });
  it("is as wide as the caption when it prints a big absolute difference", () => {
    const cfg = line(
      {
        data: {
          categories: ["A", "B", "C", "D", "E"],
          series: [
            { name: "Brand A", values: [900000, 950000, 1000000, 1200000, 1800000] },
            { name: "Brand B", values: [400000, 420000, 410000, 450000, 490000] },
          ],
        },
      },
      { from: 0, to: 4, percent: false },
    );
    const s = buildChart({ ...cfg, width: 640 } as ChartConfig);
    const cap = inkOf(s.nodes.find((n) => n.name === "diff-label") as TextNode);
    for (const n of s.nodes.filter((n): n is TextNode => n.kind === "text" && /^series-label-\d+$/.test(n.name ?? "")))
      expect(inkOf(n).x0).toBeGreaterThanOrEqual(cap.x1 - 0.5);
  });
});

describe("the lead of an arrow from a value line", () => {
  it("is taken at one category, where the arrow is drawn from the line", () => {
    const cfg = line({
      decorations: {
        seriesLabels: true,
        valueAxis: true,
        valueLines: [{ mode: "mean" }],
        difference: { from: 4, to: 4, fromValueLine: 0 },
      },
    } as never);
    const s = buildChart(cfg);
    expect(s.nodes.some((n) => n.name === "diff-line")).toBe(true);
    expect(plotWidth(cfg)).toBeLessThan(noLead(cfg) - 1);
    const line1 = s.nodes.find((n) => n.name === "diff-line") as LineNode;
    for (const t of s.nodes.filter((n): n is TextNode => n.kind === "text" && /^series-label-/.test(n.name ?? "")))
      expect(inkOf(t).x0).toBeGreaterThan(line1.x1);
  });
});

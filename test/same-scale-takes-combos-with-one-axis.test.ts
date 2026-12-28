import { describe, expect, it } from "vitest";
import { buildChart, valueExtent } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/** Same scale left every combo out, also one whose lines stand on the columns' own axis. */
const combo = (more: Partial<ChartConfig> = {}): ChartConfig => ({
  kind: "combo",
  width: 480,
  height: 300,
  data: {
    categories: ["A", "B"],
    series: [
      { name: "One", values: [10, 20] },
      { name: "Two", values: [5, 15] },
      { name: "Plan", type: "line", values: [30, 32] },
    ],
  },
  decorations: { valueAxis: true, segmentLabels: false },
  ...more,
});
const as = (columns: NonNullable<ChartConfig["combo"]>["columns"]) => combo({ combo: { columns } });

describe("the range of a combo on one axis", () => {
  it("holds the columns, as they are drawn, and the lines", () => {
    expect(valueExtent(combo())).toEqual({ min: 0, max: 35 });
    expect(valueExtent(as("clustered"))).toEqual({ min: 0, max: 32 });
    expect(valueExtent(as("area"))).toEqual({ min: 0, max: 35 });
    expect(valueExtent(as("waterfall"))!.max).toBeGreaterThanOrEqual(50);
  });

  it("reaches down to a line under the columns, and over the highest line's label", () => {
    const cfg = as("clustered");
    cfg.data.series[2].values = [-8, 32];
    expect(valueExtent(cfg)!.min).toBe(-8);
    expect(valueExtent({ ...cfg, decorations: { segmentLabels: true } })!.max).toBeGreaterThan(33);
  });

  it("is none where the lines have an axis of their own", () => {
    expect(valueExtent(combo({ secondaryAxis: true }))).toBeNull();
    expect(valueExtent(combo({ combo: { lineAxes: "independent" } }))).toBeNull();
    for (const columns of ["stacked100", "mekko"] as const) expect(valueExtent(as(columns))).toBeNull();
    expect(valueExtent(combo({ pareto: true }))).toBeNull();
  });

  it("ends at the tallest stack of columns side by side, and holds a line under them", () => {
    const side = (sign: number, line: number[]): ChartConfig => {
      const cfg = combo({ horizontal: false });
      cfg.data.series = [
        { name: "One", values: [100 * sign, 90 * sign], stack: 0 },
        { name: "Two", values: [95 * sign, 100 * sign], stack: 1 },
        { name: "Plan", type: "line", values: line },
      ];
      return cfg;
    };
    const nodes = (cfg: ChartConfig, name: RegExp) => buildChart(cfg).nodes.filter((n) => name.test(n.name ?? ""));
    const tallest = (cfg: ChartConfig) =>
      nodes(cfg, /^seg/).reduce((h, n) => Math.max(h, n.kind === "rect" ? n.h : 0), 0);
    const alone = side(1, [20, 30]);
    const plain: ChartConfig = {
      ...alone,
      kind: "stacked",
      data: { ...alone.data, series: alone.data.series.slice(0, 2) },
    };
    expect(tallest(alone)).toBeGreaterThan(tallest(plain) * 0.9);
    const [a, b] = nodes(side(-1, [-150, -160]), /^combo-marker/).map((n) => JSON.stringify({ ...n, x: 0, name: "" }));
    expect(a).not.toBe(b);
  });

  it("draws the columns to the scale it is given", () => {
    const bar = (max: number) =>
      buildChart(combo({ scale: { max } }))
        .nodes.filter((n) => n.kind === "rect" && /^seg/.test(n.name ?? ""))
        .reduce((h, n) => Math.max(h, n.kind === "rect" ? n.h : 0), 0);
    expect(bar(100) * 2).toBeCloseTo(bar(50), 0);
  });
});

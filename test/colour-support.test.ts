import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

/**
 * `series.color` and per-cell `series.colors` are documented per kind (README,
 * MANUAL "Colors and style", skill/reference.md). This is the matrix that
 * documentation states: a kind listed there must draw the colour it is given.
 */
const paints = (cfg: ChartConfig, col: string) =>
  buildChart(cfg).nodes.some((n) =>
    (["fill", "stroke", "color"] as const).some(
      (k) => String((n as unknown as Record<string, unknown>)[k] ?? "").toLowerCase() === col,
    ),
  );

const withColors = (kind: ChartConfig["kind"]) => {
  const cfg = JSON.parse(JSON.stringify(sampleConfig(kind))) as ChartConfig;
  cfg.data.series[0].colors = cfg.data.categories.map(() => "#123456");
  return cfg;
};
const withColor = (kind: ChartConfig["kind"]) => {
  const cfg = JSON.parse(JSON.stringify(sampleConfig(kind))) as ChartConfig;
  cfg.data.series.forEach((s) => (s.color = "#654321"));
  return cfg;
};

/** Kinds that draw `colors` (a mark per cell). */
const CELL_COLORS = [
  "stacked",
  "clustered",
  "stacked100",
  "line",
  "combo",
  "pie",
  "doughnut",
  "cascade",
  "funnel",
  "waffle",
  "mekko",
  "butterfly",
  "boxplot",
  "violin",
  "tilemap",
  "treemap",
] as const;
/** Kinds that draw `color`. */
const SERIES_COLOR = [
  "stacked",
  "clustered",
  "stacked100",
  "line",
  "combo",
  "mekko",
  "area",
  "butterfly",
  "boxplot",
  "radar",
  "tilemap",
  "violin",
  "waterfall",
] as const;

describe("colour support matrix", () => {
  for (const k of CELL_COLORS)
    it(`${k} draws per-cell colors`, () => expect(paints(withColors(k), "#123456")).toBe(true));
  for (const k of SERIES_COLOR) it(`${k} draws series.color`, () => expect(paints(withColor(k), "#654321")).toBe(true));

  it("a flat sunburst draws per-cell colors", () => {
    const cfg = {
      kind: "sunburst",
      width: 480,
      height: 320,
      data: {
        categories: ["A", "B", "C"],
        series: [{ name: "V", values: [5, 3, 7], colors: ["#123456", null, null] }],
      },
    } as ChartConfig;
    expect(paints(cfg, "#123456")).toBe(true);
  });

  it("every kind is either listed above or documented as not honouring the field", () => {
    const known = new Set<string>([...CELL_COLORS, ...SERIES_COLOR]);
    const rest = CHART_KINDS.map((k) => k.kind).filter((k) => !known.has(k));
    // scatter, bubble, gantt, heatmap, sunburst, candlestick, area/radar colors, pie-family color, ...
    expect(rest.sort()).toEqual(["bubble", "candlestick", "gantt", "heatmap", "scatter", "sunburst"]);
  });
});

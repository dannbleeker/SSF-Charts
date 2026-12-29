/** A map too small for its mini-bars shows its first series as a plain map, not a grid of blank tiles. */
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

const cfg = (glyph: boolean, height: number): ChartConfig => {
  const base = sampleConfig("tilemap");
  const [s] = base.data.series;
  return {
    ...base,
    width: height * 1.6,
    height,
    data: { ...base.data, series: [s, { name: "Other", values: s.values.map((v) => (v ?? 0) * 2) }] },
    tilemap: { ...base.tilemap, ...(glyph ? { glyph: "bars" as const } : {}) },
  };
};

describe("mini-glyphs on a map too small for them", () => {
  it("draws the plain map instead", () => {
    expect(buildChart(cfg(true, 100)).nodes).toEqual(buildChart(cfg(false, 100)).nodes);
  });

  it("still draws the bars where they fit", () => {
    expect(buildChart(cfg(true, 500)).nodes.some((n) => n.name?.startsWith("glyph-"))).toBe(true);
  });
});

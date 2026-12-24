import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { drawsNoMarks } from "../src/core/scene";
import type { ChartConfig, ChartKind } from "../src/core/types";

/**
 * `drawsNoMarks` says a chart drew nothing but its frame. The skill refuses such a chart; a titled all-zero pie wrote a
 * slide of only its title and exited 0 when the check was `nodes.length === 0`.
 */
const withValues = (kind: ChartKind, f: (v: number | null) => number | null): ChartConfig => {
  const c = sampleConfig(kind);
  c.title = "Titled";
  c.data = { ...c.data, series: c.data.series.map((s) => ({ ...s, values: s.values.map(f) })) };
  return c;
};

describe("drawsNoMarks", () => {
  it.each(CHART_KINDS.map((k) => k.kind))("the %s sample draws marks", (kind) => {
    expect(drawsNoMarks(buildChart(sampleConfig(kind)))).toBe(false);
  });

  it.each(["pie", "doughnut", "treemap", "sunburst", "mekko"] as const)(
    "%s with zero, negative or blank values is empty",
    (kind) => {
      for (const f of [() => 0, (v: number | null) => -Math.abs(v ?? 1) - 1, () => null])
        expect(drawsNoMarks(buildChart(withValues(kind, f)))).toBe(true);
    },
  );

  it("an empty titled funnel is empty", () => {
    const c = sampleConfig("funnel");
    c.title = "Titled";
    c.data = { categories: [], series: [] };
    expect(drawsNoMarks(buildChart(c))).toBe(true);
  });

  it.each(["waterfall", "clustered", "stacked", "line", "gantt"] as const)(
    "%s with all-zero values still counts as drawn",
    (kind) => {
      expect(drawsNoMarks(buildChart(withValues(kind, () => 0)))).toBe(false);
    },
  );

  it("a one-point line and a one-bar zero waterfall are not empty", () => {
    for (const [kind, v] of [
      ["line", 4],
      ["waterfall", 0],
    ] as const) {
      const c = sampleConfig(kind);
      c.data = { categories: ["A"], series: [{ name: "S", values: [v] }] };
      expect(drawsNoMarks(buildChart(c))).toBe(false);
    }
  });
});

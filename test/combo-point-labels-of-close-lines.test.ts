import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { overlappingPairs } from "./helpers/label-ink";

/**
 * Upright, the numbers of close lines on a combo hung over their own points and were printed through each other
 * (39/36, 53/50 on ten close lines) or dropped where a total stood on them. They go through the same
 * `separatePointLabels` pass a line chart uses; one that cannot be placed clear is left out.
 */
const tenLines = (fontSize: number): ChartConfig => {
  const c = sampleConfig("combo") as ChartConfig;
  return {
    ...c,
    width: 480,
    height: 300,
    secondaryAxis: true,
    style: { fontSize },
    data: {
      ...c.data,
      series: Array.from({ length: 10 }, (_, i) => ({
        ...c.data.series[i % 3],
        name: `Series ${i + 1}`,
        values: c.data.series[i % 3].values.map((v) => (v == null ? v : v + i)),
      })),
    },
  } as ChartConfig;
};

describe("a combo's point labels of close lines", () => {
  it("no number is drawn through another, at either size", () => {
    for (const fs of [10, 18]) {
      const scene = buildChart(tenLines(fs));
      const pairs = overlappingPairs(scene, (a, b) => a.startsWith("combo-label-") && b.startsWith("combo-label-"));
      expect(pairs, `font ${fs}`).toEqual([]);
    }
  });

  it("the numbers that can be placed clear stay (a pass that dropped them all would also pass the first test)", () => {
    const count = (fs: number) =>
      buildChart(tenLines(fs)).nodes.filter((n) => n.kind === "text" && (n.name ?? "").startsWith("combo-label-"))
        .length;
    expect(count(10)).toBeGreaterThanOrEqual(6);
    expect(count(18)).toBeGreaterThanOrEqual(5);
  });
});

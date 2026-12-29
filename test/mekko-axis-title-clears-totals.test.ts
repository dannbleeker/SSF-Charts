import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { overlappingPairs } from "./helpers/label-ink";

/** An upright mekko's columns all reach the plot's top, so its first total ("690") was printed on the axis title "Share of revenue (%)". */
describe("a vertical mekko's value-axis title", () => {
  const mekko = (width: number, height: number, fontSize: number, title?: string, valueAxis = false): ChartConfig =>
    ({
      kind: "mekko",
      width,
      height,
      title,
      style: { fontSize },
      valueAxisTitle: "Share of revenue (%)",
      data: {
        categories: ["Retail", "Wholesale", "E-commerce", "Franchise"],
        series: [
          { name: "Northern Europe", values: [320, 210, 150, 80] },
          { name: "Southern Europe", values: [180, 120, 90, 70] },
          { name: "Asia Pacific", values: [100, 160, 240, 30] },
          { name: "North America", values: [90, 60, 110, 20] },
        ],
      },
      decorations: { seriesLabels: true, segmentLabels: true, categoryAxis: true, valueAxis, totals: true },
    }) as ChartConfig;

  it.each([
    [320, 200, 10],
    [480, 300, 12],
    [640, 360, 14],
    [960, 540, 18],
  ])("stands over the column totals, not on them: %ix%i at %ipt", (w, h, fs) => {
    for (const [title, axis] of [
      [undefined, true],
      ["Revenue by channel and region", true],
      [undefined, false],
    ] as const) {
      const scene = buildChart(mekko(w, h, fs, title, axis));
      expect(
        scene.nodes.some((n) => n.name === "value-axis-title"),
        "the unit is still drawn",
      ).toBe(true);
      expect(
        overlappingPairs(scene, (a, b) => [a, b].includes("value-axis-title") && /^total-|title/.test(a + b)),
        `${title ?? "untitled"}`,
      ).toEqual([]);
    }
  });
});

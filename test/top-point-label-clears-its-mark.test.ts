import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * A line reaching the top of its axis had no room above the plot for the label of that point: the label was clamped
 * to the canvas and printed on its own marker. The plot gets the room the label needs, and a chart whose labels
 * have it already is drawn as before.
 */
const line = (top: number, extra: Partial<ChartConfig> = {}) =>
  ({
    kind: "line",
    width: 640,
    height: 360,
    data: {
      categories: ["P1", "P2", "P3", "P4", "P5"],
      series: [{ name: "S0", values: [82, 87, 84, 89, top] }],
    },
    decorations: { segmentLabels: true },
    ...extra,
  }) as ChartConfig;

const lastLabelAgainstMarker = (cfg: ChartConfig) => {
  const s = buildChart(cfg);
  const label = s.nodes.find((n) => n.name === "label-0-4") as TextNode;
  const marker = s.nodes.find((n) => n.name === "marker-0-4") as RectNode;
  return { label: inkOf(label), marker };
};

describe("the label of a point at the top of the axis", () => {
  for (const [name, cfg] of [
    ["untitled", line(100)],
    ["titled", line(100, { title: "Price" })],
  ] as const)
    it(`stands over its marker: ${name}`, () => {
      const { label, marker } = lastLabelAgainstMarker(cfg);
      expect(label.y1).toBeLessThanOrEqual(marker.y + 0.5);
      expect(label.y0).toBeGreaterThanOrEqual(0);
    });

  it("leaves a chart whose labels have room as it was", () => {
    const top = (cfg: ChartConfig) =>
      Math.min(
        ...buildChart(cfg)
          .nodes.filter((n) => n.kind === "line")
          .map((n) => (n as { y1: number }).y1),
      );
    const bare = line(80, { decorations: { segmentLabels: false, gridlines: true, valueAxis: true } });
    const labelled = line(80, { decorations: { segmentLabels: true, gridlines: true, valueAxis: true } });
    expect(top(labelled)).toBe(top(bare));
  });
});

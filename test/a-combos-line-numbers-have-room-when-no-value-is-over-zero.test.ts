import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

describe.each([["stacked"], ["clustered"], ["area"], ["waterfall"]] as const)("a combo over %s columns", (columns) => {
  it.each([0, -1])("draws the number over a line whose highest value is %s whole and at its size", (top) => {
    const cfg: ChartConfig = {
      kind: "combo",
      width: 320,
      height: 400,
      combo: { columns },
      decorations: { segmentLabels: true },
      data: {
        categories: ["A", "B", "C"],
        series: [
          { name: "S", values: [-50, -20, -40] },
          { name: "L", type: "line", values: [top, -30, -10] },
        ],
      },
    };
    const labels = buildChart(cfg).nodes.filter(
      (n): n is TextNode => n.kind === "text" && !!n.name?.startsWith("combo-label-0-"),
    );
    expect(labels).toHaveLength(3);
    for (const l of labels) {
      expect(l.fontSize).toBeCloseTo(labels[1].fontSize);
      expect(l.y).toBeGreaterThanOrEqual(-0.1);
    }
    expect(labels[0].fontSize).toBeGreaterThanOrEqual(9);
  });
});

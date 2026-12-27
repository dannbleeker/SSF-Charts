import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode } from "../src/core/scene";

/** A step of +8 and -6 from 95 reaches 103, though it ends at 97: the axis ended at 100 and drew the +8 five high. */
it("a combo's waterfall draws a step of ups and downs to its own height under a line near the peak", () => {
  const { nodes } = buildChart({
    kind: "combo",
    width: 640,
    height: 360,
    combo: { columns: "waterfall" },
    waterfall: { totalIndices: [0, 3] },
    data: {
      categories: ["Open", "Q1", "Q2", "Close"],
      series: [
        { name: "Up", values: [95, 8, 3, null] },
        { name: "Down", values: [0, -6, -2, null] },
        { name: "Line", type: "line", values: [99, 99, 99, 99] },
      ],
    },
    decorations: { valueAxis: true, segmentLabels: true },
  });
  const height = (name: string) => (nodes.find((n) => n.name === name) as RectNode).h;
  expect(height("bar-1-s0") / height("bar-1-s1")).toBeCloseTo(8 / 6, 1);
});

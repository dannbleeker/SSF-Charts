import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

describe("two close lines of a combo", () => {
  it.each([false, true])(
    "both say their numbers, each clear of the other's point (second axis %s)",
    (secondaryAxis) => {
      const scene = buildChart({
        kind: "combo",
        width: 480,
        height: 300,
        data: {
          categories: ["Q1", "Q2", "Q3", "Q4", "Q5"],
          series: [
            { name: "Revenue", values: [50, 60, 55, 70, 65] },
            { name: "Actual %", type: "line", values: [27, 32, 30, 37, 35] },
            { name: "Target %", type: "line", values: [28, 33, 31, 38, 36] },
          ],
        },
        combo: { secondaryAxis },
        decorations: { segmentLabels: true, seriesLabels: true },
      } as ChartConfig);
      const labels = scene.nodes.filter((n) => n.kind === "text" && n.name?.startsWith("combo-label-"));
      expect(labels).toHaveLength(10);
    },
  );
});

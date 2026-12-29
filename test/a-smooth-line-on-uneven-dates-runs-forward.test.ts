import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { LineNode, RectNode } from "../src/core/scene";

const dates = ["2024-01-01", "2024-01-08", "2024-03-01", "2024-03-08", "2024-06-01", "2024-06-08"];
const chart = (over: Partial<ChartConfig>): ChartConfig =>
  ({
    kind: "line",
    width: 480,
    height: 300,
    data: {
      categories: dates,
      series: [
        { name: "Actual", values: [20, 60, 30, 70, 40, 55] },
        { name: "Plan", values: [10, 20, 15, 25, 20, 30] },
      ],
    },
    ...over,
  }) as ChartConfig;

describe("a line on uneven dates", () => {
  it.each([false, true])("never runs back in time when smoothed (sideways %s)", (horizontal) => {
    const scene = buildChart(chart({ horizontal, decorations: { smooth: true, fillBetween: [0, 1] } }));
    const pieces = scene.nodes.filter((n): n is LineNode => n.kind === "line" && /^line-/.test(n.name ?? ""));
    expect(pieces.length).toBeGreaterThan(20);
    for (const n of pieces) expect((horizontal ? n.y2 - n.y1 : n.x2 - n.x1) >= -0.01).toBe(true);
  });

  it("cuts the fill of a bridged centre step where the line jumps", () => {
    const cfg = chart({ decorations: { stepped: "center", bridgeGaps: true, fillBetween: [0, 1] } });
    cfg.data = {
      categories: ["2024-01-01", "2024-03-01", "2024-04-01", "2024-10-01"],
      series: [
        { name: "Actual", values: [60, null, 30, 30] },
        { name: "Plan", values: [10, 10, 10, 10] },
      ],
    };
    const nodes = buildChart(cfg).nodes;
    const riser = nodes.find(
      (n): n is LineNode => n.kind === "line" && n.name?.startsWith("line-0-") === true && n.x1 === n.x2,
    )!;
    const slabs = nodes.filter((n): n is RectNode => n.kind === "rect" && !!n.name?.startsWith("fill-between-"));
    expect(slabs.length).toBeGreaterThan(0);
    // No slab straddles the jump.
    expect(slabs.filter((s) => s.x < riser.x1 - 0.5 && s.x + s.w > riser.x1 + 0.5)).toEqual([]);
  });
});

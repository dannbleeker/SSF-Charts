import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/** Bubbles in a tight cluster, so overlap relief moves them. */
const cluster = (extra: Partial<ChartConfig> = {}): ChartConfig =>
  ({
    kind: "bubble",
    width: 480,
    height: 300,
    data: {
      categories: ["a", "b", "c", "d"],
      series: [
        { name: "X", values: [50, 51, 52, 90] },
        { name: "Y", values: [50, 50, 50, 20] },
        { name: "Size", values: [40, 40, 40, 10] },
      ],
    },
    ...extra,
  }) as ChartConfig;

describe("a scatter's trail and size key", () => {
  it("runs the trail through the markers where they are drawn", () => {
    const { nodes } = buildChart(
      cluster({ scatter: { spread: "x", spreadLimit: 8 }, decorations: { trajectory: true } }),
    );
    const marks = nodes.filter((n) => n.name?.startsWith("point-"));
    const centres = marks.map((n) => (n.kind === "ellipse" ? [n.cx, n.cy] : [NaN, NaN]));
    const legs = nodes.filter((n) => n.kind === "line" && /^trajectory-\d+$/.test(n.name ?? ""));
    expect(legs).toHaveLength(3);
    legs.forEach((l, i) => {
      if (l.kind !== "line") return;
      expect([l.x1, l.y1]).toEqual(centres[i]);
      expect([l.x2, l.y2]).toEqual(centres[i + 1]);
    });
  });
});

import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";

const numbers = (n: number) =>
  buildChart({
    kind: "line",
    horizontal: true,
    width: 480,
    height: 300,
    decorations: { segmentLabels: true },
    data: {
      categories: Array.from({ length: n }, (_, c) => `W${c + 1}`),
      series: [{ name: "S", values: Array.from({ length: n }, (_, c) => 100 + (c % 3)) }],
    },
  }).nodes.filter((t): t is TextNode => t.kind === "text" && /^label-/.test(t.name ?? ""));

describe("a sideways line chart's numbers", () => {
  it("shrink to the pitch of its rows, and never overlap down the chart", () => {
    const drawn = numbers(30).sort((a, b) => a.y - b.y);
    expect(drawn).toHaveLength(30);
    for (let i = 1; i < drawn.length; i++)
      expect(drawn[i].y - drawn[i - 1].y).toBeGreaterThanOrEqual(drawn[i].fontSize);
  });

  it("are left out where the rows are too close to read them", () => {
    expect(numbers(52)).toEqual([]);
  });

  it("keep the chart's size on a chart with room", () => {
    expect(numbers(5).map((t) => t.fontSize)).toEqual([10, 10, 10, 10, 10]);
  });
});

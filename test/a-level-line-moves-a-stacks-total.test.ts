import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** A clustered-stacked chart names its totals per stack, which the value-line passes did not know as totals. */
describe("a value line never strikes through a stack's total", () => {
  const chart = (value: number): ChartConfig => ({
    kind: "stacked",
    width: 480,
    height: 300,
    decorations: { totals: true, valueLines: [{ mode: "value", value }] },
    data: {
      categories: ["2022", "2023", "2024"],
      series: [
        { name: "A", values: [10, 12, 14], stack: 0 },
        { name: "B", values: [5, 6, 8], stack: 0 },
        { name: "C", values: [7, 9, 4], stack: 1 },
        { name: "D", values: [2, 3, 6], stack: 1 },
      ],
    },
  });

  it("at any level from 1 to 24", () => {
    const struck: string[] = [];
    for (let value = 1; value <= 24; value += 0.25) {
      const { nodes } = buildChart(chart(value));
      const line = nodes.find((n): n is LineNode => n.kind === "line" && n.name === "value-line-0")!;
      for (const t of nodes.filter((n): n is TextNode => n.kind === "text" && /^total-/.test(n.name ?? ""))) {
        const box = tightBox(t);
        const ink = box.h - t.fontSize * 0.53;
        const top = box.y + t.fontSize * 0.265;
        if (line.y1 > top && line.y1 < top + ink && line.x1 < box.x + box.w && line.x2 > box.x)
          struck.push(`${value}: ${t.name}`);
      }
    }
    expect(struck).toEqual([]);
  });
});

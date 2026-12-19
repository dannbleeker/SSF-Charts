import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

const peak = (extra: any = {}) => {
  const s = buildChart({
    kind: "combo",
    width: 640,
    height: 360,
    ...extra,
    data: {
      categories: ["A", "B", "C"],
      series: [
        { name: "S", values: [1, 2, 1] },
        { name: "T", values: [4, 2, 6] },
      ],
    },
  } as any);
  const labels = (s.nodes as any[]).filter((n) => n.kind === "text" && /^combo-label/.test(n.name ?? ""));
  return { s, labels };
};

describe("a combo line that sets the axis maximum", () => {
  for (const [what, extra] of [
    ["untitled", {}],
    ["titled", { title: "Sales" }],
  ] as const) {
    it(`keeps its peak label at the chart's label size and on the chart (${what})`, () => {
      const { labels } = peak(extra);
      expect(labels.length).toBe(3);
      for (const l of labels) {
        expect(l.fontSize, `label ${l.text} size`).toBe(10);
        expect(l.y, `label ${l.text} top`).toBeGreaterThanOrEqual(0);
      }
    });
  }
});

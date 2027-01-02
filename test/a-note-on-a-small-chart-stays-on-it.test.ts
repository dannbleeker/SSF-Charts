import { describe, it, expect } from "vitest";
import { buildChart } from "../src/core/chart";
import { textWidth, type TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
describe("a note on a small chart stays on it", () => {
  const data = {
    categories: ["a", "b", "c", "d", "e"],
    series: [
      { name: "X", values: [1, 2, 3, 4, 5] },
      { name: "Y", values: [2, 5, 4, 8, 7] },
      { name: "Trend", values: [1, 1, 1, 1, 1] },
    ],
  };
  for (const kind of ["scatter", "bubble"] as const)
    for (const trendDegree of [1, 2])
      it(`${kind} ${trendDegree}`, () => {
        for (const [width, height] of [
          [100, 100],
          [140, 120],
          [200, 150],
          [300, 200],
          [480, 300],
        ])
          for (const fontSize of [8, 10, 14, 24, 32]) {
            const cfg: ChartConfig = { kind, width, height, data, style: { fontSize }, scatter: { trendDegree } };
            for (const n of buildChart(cfg).nodes.filter(
              (n): n is TextNode => n.kind === "text" && n.name === "trend-stats",
            )) {
              const w = textWidth(n.text, n.fontSize);
              const x = n.align === "right" ? n.x + n.w - w : n.x;
              expect(x, `${width}x${height} ${fontSize}`).toBeGreaterThanOrEqual(-0.5);
              expect(n.text).toMatch(/^R² = [\d.]+/);
              expect(n.text.includes("…")).toBe(false);
            }
          }
      });
  it("keeps a callout inside a low chart", () => {
    for (const fontSize of [24, 32]) {
      const cfg: ChartConfig = {
        kind: "stacked",
        width: 300,
        height: 60,
        style: { fontSize },
        data: { categories: ["a", "b", "c"], series: [{ name: "s", values: [1, 2, 3] }] },
        decorations: { callouts: [{ category: 2, series: 0, text: "Launch" }] },
      };
      for (const n of buildChart(cfg).nodes)
        if (n.kind === "rect" && n.name?.startsWith("callout-box")) {
          expect(n.y).toBeGreaterThanOrEqual(-0.3);
          expect(n.y + n.h).toBeLessThanOrEqual(cfg.height + 0.3);
        }
    }
  });
});

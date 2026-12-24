import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * A line or area chart's Target tick is as long as the category is wide (up to 52 pt), centred on the point, and the
 * first and last points of a narrow chart stand nearer the edge than that: at 240 wide with five categories the first
 * tick began 3 pt left of the canvas.
 */
const chart = (kind: ChartConfig["kind"], width: number, height: number, horizontal: boolean): ChartConfig =>
  ({
    kind,
    width,
    height,
    horizontal,
    data: {
      categories: ["A", "B", "C", "D", "E"],
      series: [
        { name: "S", values: [10, 12, 9, 14, 11] },
        { name: "Target", values: [11, 11, 11, 11, 11] },
      ],
    },
  }) as ChartConfig;

describe("a target tick on a narrow chart", () => {
  for (const kind of ["line", "area", "clustered", "waterfall"] as const)
    for (const horizontal of [false, true])
      it(`stays on the canvas: ${kind}${horizontal ? " sideways" : ""}`, () => {
        for (const [w, h] of [
          [240, 240],
          [160, 300],
          [320, 140],
          [520, 320],
        ]) {
          const ticks = buildChart(chart(kind, w, h, horizontal)).nodes.flatMap((n) =>
            n.kind === "line" && /^target-\d+$/.test(n.name ?? "") ? [n] : [],
          );
          expect(ticks.length).toBe(5);
          for (const t of ticks) {
            const along = horizontal ? [t.y1, t.y2] : [t.x1, t.x2];
            const limit = horizontal ? h : w;
            expect(Math.min(along[0], along[1]), `${t.name} at ${w}x${h}`).toBeGreaterThanOrEqual(0);
            expect(Math.max(along[0], along[1]), `${t.name} at ${w}x${h}`).toBeLessThanOrEqual(limit);
          }
        }
      });
});

import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { overlappingPairs } from "./helpers/label-ink";

/**
 * A callout on the tallest column hovers over a total that is already in the top
 * few points of the chart: the clamp that keeps the bubble on the canvas pushed
 * it down onto the totals row, and 960x540 [100, 40, 20] covered the first
 * column's "100" (125 pt2). The bubble now steps sideways to the nearest spot
 * that covers no label.
 */

const cats = (n: number) => Array.from({ length: n }, (_, i) => "C" + (i + 1));
const chart = (width: number, height: number, values: number[], category: number, text = "Note this"): ChartConfig =>
  ({
    kind: "stacked",
    width,
    height,
    data: { categories: cats(values.length), series: [{ name: "A", values }] },
    decorations: { totals: true, callouts: [{ text, category }] },
  }) as ChartConfig;

const calloutPairs = (cfg: ChartConfig) =>
  overlappingPairs(
    buildChart(cfg),
    (a, b) => (/^callout-text-/.test(a) && /^total-/.test(b)) || (/^callout-text-/.test(b) && /^total-/.test(a)),
  );

describe("callout against the column totals", () => {
  it("the reported chart: first of [100, 40, 20] at 960x540", () => {
    expect(calloutPairs(chart(960, 540, [100, 40, 20], 0))).toEqual([]);
  });

  it("holds over sizes, shapes of data, anchors and texts", () => {
    const sizes = [
      [480, 300],
      [640, 400],
      [800, 450],
      [960, 540],
      [1200, 675],
      [1600, 900],
    ];
    const shapes = (n: number) => [
      Array.from({ length: n }, (_, i) => 100 - (80 * i) / n),
      Array.from({ length: n }, (_, i) => 20 + (80 * i) / n),
      Array.from({ length: n }, (_, i) => (i === Math.floor(n / 2) ? 100 : 20 + ((i * 7) % 30))),
    ];
    const bad: string[] = [];
    for (const [w, h] of sizes)
      for (const n of [3, 5, 8, 12, 20])
        for (const [s, values] of shapes(n).entries())
          for (const category of [0, Math.floor(n / 2), n - 1])
            for (const text of ["Note this", "A rather long callout label"])
              for (const p of calloutPairs(chart(w, h, values, category, text)))
                bad.push(`${w}x${h} n=${n} shape=${s} at=${category} "${text}": ${p}`);
    expect(bad).toEqual([]);
  });

  it("moves the whole bubble together and keeps it on the canvas", () => {
    const scene = buildChart(chart(960, 540, [100, 40, 20], 0));
    const text = scene.nodes.find((n) => n.name === "callout-text-0") as TextNode;
    const box = scene.nodes.find((n) => n.name === "callout-box-0") as RectNode;
    expect(box.x).toBe(text.x);
    expect(text.x).toBeGreaterThanOrEqual(0);
    expect(text.x + text.w).toBeLessThanOrEqual(960);
  });

  it("leaves a bubble that covers no total where the layout put it", () => {
    const scene = buildChart(chart(960, 540, [40, 100, 20], 0));
    const text = scene.nodes.find((n) => n.name === "callout-text-0") as TextNode;
    const column = scene.nodes.find((n) => n.name === "total-0") as TextNode;
    // Centred over its own column, which is where a callout is drawn.
    expect(text.x + text.w / 2).toBeCloseTo(column.x + column.w / 2, 5);
  });
});

import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig, ChartKind } from "../src/core/types";
import { overlappingPairs } from "./helpers/label-ink";

/**
 * A mekko has no value axis, so its difference arrow is not drawn and the
 * caption stands alone on the plot ceiling, in the row of the column totals and
 * with the top of the canvas over its head. Seven columns at 480x300 put "+100%"
 * on the fourth column's total (40.6 pt2) and no upward nudge could clear it.
 * The caption may now step down, a couple of lines at most, to the first clear
 * spot.
 */

const cats = (n: number) => Array.from({ length: n }, (_, i) => "C" + (i + 1));
const chart = (
  kind: ChartKind,
  width: number,
  height: number,
  n: number,
  difference: { from: number; to: number },
): ChartConfig => {
  const a = Array.from({ length: n }, (_, i) => 10 + 5 * i);
  return {
    kind,
    width,
    height,
    data: {
      categories: cats(n),
      series: [
        { name: "A", values: a },
        { name: "B", values: a.map((v) => v / 2) },
      ],
    },
    decorations: { difference, totals: true },
  } as ChartConfig;
};

const diffPairs = (cfg: ChartConfig) =>
  overlappingPairs(
    buildChart(cfg),
    (a, b) => (a === "diff-label" && /^total-/.test(b)) || (b === "diff-label" && /^total-/.test(a)),
  );

describe("mekko difference caption against the column totals", () => {
  it("the reported chart: 7 columns, difference 0 to 2, at 480x300", () => {
    expect(diffPairs(chart("mekko", 480, 300, 7, { from: 0, to: 2 }))).toEqual([]);
  });

  it("holds over sizes, column counts and column pairs", () => {
    const sizes = [
      [480, 300],
      [640, 400],
      [800, 450],
      [960, 540],
      [1200, 675],
      [1600, 900],
    ];
    const bad: string[] = [];
    for (const kind of ["mekko", "stacked100"] as ChartKind[])
      for (const [w, h] of sizes)
        for (const n of [4, 5, 7, 10, 14, 20])
          for (const [from, to] of [
            [0, 2],
            [0, 1],
            [1, 3],
            [2, 0],
            [0, n - 1],
          ])
            for (const p of diffPairs(chart(kind, w, h, n, { from, to })))
              bad.push(`${kind} ${w}x${h} n=${n} ${from}->${to}: ${p}`);
    expect(bad).toEqual([]);
  });

  it("keeps the caption in the chart's row when no total is in the way", () => {
    const scene = buildChart(chart("mekko", 960, 540, 4, { from: 0, to: 1 }));
    const label = scene.nodes.find((n) => n.name === "diff-label") as { y: number; fontSize: number };
    const totals = scene.nodes.filter((n) => /^total-/.test(n.name ?? "")) as { y: number }[];
    expect(label).toBeTruthy();
    expect(Math.abs(label.y - totals[0].y)).toBeLessThan(label.fontSize * 4);
  });

  it("does not move a caption that was already clear on a measurable chart", () => {
    const cfg = chart("stacked", 960, 540, 6, { from: 0, to: 2 });
    const scene = buildChart(cfg);
    const arrow = scene.nodes.find((n) => n.name === "diff-line") as { y1: number; y2: number };
    const label = scene.nodes.find((n) => n.name === "diff-label") as { y: number; h: number };
    expect(label.y + label.h / 2).toBeCloseTo((arrow.y1 + arrow.y2) / 2, 5);
  });
});

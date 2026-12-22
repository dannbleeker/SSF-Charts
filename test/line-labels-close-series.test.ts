import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf, overlappingPairs } from "./helpers/label-ink";

/**
 * Value labels of line series that run close together. Every point label hung
 * `fs * 1.65` over its own point and nothing separated them, so Alpha [10..40]
 * against Beta [12..41] at 480x300 printed "40" through "41" (49.9 pt2 shared).
 * The fix sends the lower series' label BELOW its point where, and only where,
 * the two would collide.
 */

const cats = (n: number) => Array.from({ length: n }, (_, i) => "C" + (i + 1));
const line = (width: number, height: number, n: number, gap: number, series = 2): ChartConfig =>
  ({
    kind: "line",
    width,
    height,
    data: {
      categories: cats(n),
      series: Array.from({ length: series }, (_, s) => ({
        name: "S" + s,
        values: cats(n).map((_, i) => 10 * (i + 1) + s * gap),
      })),
    },
    decorations: {},
  }) as ChartConfig;

const pointLabelPairs = (cfg: ChartConfig) =>
  overlappingPairs(buildChart(cfg), (a, b) => /^label-\d+-\d+$/.test(a) && /^label-\d+-\d+$/.test(b));

describe("line point labels of close series", () => {
  it("the reported chart: Alpha and Beta one unit apart", () => {
    const cfg = {
      ...line(480, 300, 4, 0),
      data: {
        categories: cats(4),
        series: [
          { name: "Alpha", values: [10, 20, 30, 40] },
          { name: "Beta", values: [12, 22, 31, 41] },
        ],
      },
    } as ChartConfig;
    expect(pointLabelPairs(cfg)).toEqual([]);
  });

  it("holds over sizes, category counts and gaps between the series", () => {
    const sizes = [
      [480, 300],
      [640, 400],
      [800, 450],
      [960, 540],
      [1200, 675],
      [1600, 900],
    ];
    const bad: string[] = [];
    for (const [w, h] of sizes)
      for (const n of [4, 8, 12, 20])
        for (const gap of [0.5, 1, 2, 3])
          for (const series of [2, 3])
            for (const p of pointLabelPairs(line(w, h, n, gap, series)))
              bad.push(`${w}x${h} n=${n} gap=${gap} s=${series}: ${p}`);
    expect(bad).toEqual([]);
  });

  it("leaves labels where they were when the lines are apart", () => {
    const scene = buildChart(line(480, 300, 4, 60));
    const labels = scene.nodes.filter((n) => /^label-\d+-\d+$/.test(n.name ?? ""));
    expect(labels.length).toBe(8);
    for (const l of labels) expect((l as { valign?: string }).valign).toBe("bottom");
  });

  it("keeps a moved label near its own point and off its marker", () => {
    const scene = buildChart(line(480, 300, 4, 1));
    const label = scene.nodes.find((n) => n.name === "label-0-3") as TextNode;
    const marker = scene.nodes.find((n) => n.name === "marker-0-3") as RectNode;
    const box = inkOf(label);
    const mx = marker.x + marker.w / 2;
    const my = marker.y + marker.h / 2;
    const covers = box.x0 < mx && box.x1 > mx && box.y0 < my && box.y1 > my;
    expect(covers).toBe(false);
    const centre = (box.y0 + box.y1) / 2;
    expect(Math.abs(centre - my)).toBeLessThan(label.fontSize * 4);
  });
});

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

describe("line point labels: which side, and the other lines' markers", () => {
  const cats4 = ["Q1", "Q2", "Q3", "Q4"];
  const labelOf = (scene: ReturnType<typeof buildChart>, si: number, c: number) =>
    scene.nodes.find((n) => n.name === `label-${si}-${c}`) as TextNode;
  const markerOf = (scene: ReturnType<typeof buildChart>, si: number, c: number) =>
    scene.nodes.find((n) => n.name === `marker-${si}-${c}`) as RectNode;

  it("a lower line's number goes under its own point, not above the higher line's number", () => {
    const scene = buildChart({
      kind: "line",
      width: 480,
      height: 300,
      data: {
        categories: cats4,
        series: [
          { name: "Alpha", values: [40, 41, 42, 43] },
          { name: "Beta", values: [41, 42, 43, 44] },
        ],
      },
      decorations: { labels: true },
    } as ChartConfig);
    for (let c = 0; c < 4; c++) {
      const lower = inkOf(labelOf(scene, 0, c));
      const upper = inkOf(labelOf(scene, 1, c));
      const mark = markerOf(scene, 0, c);
      expect(lower.y0).toBeGreaterThan(mark.y);
      expect(upper.y1).toBeLessThan(mark.y);
    }
  });

  it("no number stands on the marker of another line in its category", () => {
    const scene = buildChart({
      kind: "line",
      width: 480,
      height: 240,
      data: {
        categories: ["2023", "2025"],
        series: [
          { name: "Our brand", values: [18, 23] },
          { name: "Competitor A", values: [27, 25] },
          { name: "Competitor B", values: [22, 19] },
          { name: "Competitor C", values: [12, 12] },
          { name: "Own label", values: [9, 11] },
        ],
      },
      decorations: { labels: true },
    } as ChartConfig);
    const bad: string[] = [];
    for (const label of scene.nodes.filter((n) => /^label-\d+-\d+$/.test(n.name ?? "")) as TextNode[]) {
      const [, si, c] = label.name!.split("-").map(Number);
      const ink = inkOf(label);
      for (const m of scene.nodes.filter((n) => n.name?.endsWith(`-${c}`) && /^marker-/.test(n.name)) as RectNode[]) {
        if (m.name === `marker-${si}-${c}`) continue;
        if (m.y < ink.y1 && m.y + m.h > ink.y0) bad.push(`${label.name} "${label.text}" on ${m.name}`);
      }
    }
    expect(bad).toEqual([]);
  });

  it("a pack of close lines is numbered under the pack, in the order of the lines", () => {
    const scene = buildChart({
      kind: "line",
      width: 480,
      height: 300,
      data: {
        categories: cats4,
        series: [
          { name: "A", values: [40, 41, 42, 43] },
          { name: "B", values: [41, 42, 43, 44] },
          { name: "C", values: [42, 43, 44, 45] },
          { name: "D", values: [39, 40, 41, 42] },
        ],
      },
      decorations: { labels: true },
    } as ChartConfig);
    for (let c = 0; c < 4; c++) {
      // Top down: the line that is highest first, whatever its series order.
      const byValue = [0, 1, 2, 3].sort((a, b) => markerOf(scene, a, c).y - markerOf(scene, b, c).y);
      const tops = byValue.map((si) => inkOf(labelOf(scene, si, c)).y0);
      expect(tops, `category ${c}`).toEqual([...tops].sort((a, b) => a - b));
    }
  });
});

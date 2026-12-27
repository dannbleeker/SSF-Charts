import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { contrastRatio } from "../src/core/color";
import { tightBox } from "../src/core/collide";
import { lineMeetsBox } from "../src/core/layout/line-labels";
import {
  textWidth,
  type EllipseNode,
  type LineNode,
  type RectNode,
  type SceneNode,
  type TextNode,
} from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const nodesOf = (cfg: unknown) => buildChart(cfg as ChartConfig).nodes;
const texts = (nodes: SceneNode[], name: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && name.test(n.name ?? ""));
const rects = (nodes: SceneNode[], name: RegExp) =>
  nodes.filter((n): n is RectNode => n.kind === "rect" && name.test(n.name ?? ""));
type Box = { x: number; y: number; w: number; h: number };
const meet = (a: Box, b: Box) => a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;

describe("a scatter's trajectory", () => {
  it("runs beside the names of its points, not through them", () => {
    const paths = [
      [
        [10, 20, 35, 50, 55, 70, 80],
        [20, 40, 30, 60, 80, 75, 95],
      ],
      [
        [50, 40, 60, 30, 70, 45],
        [20, 25, 40, 55, 60, 90],
      ],
    ];
    for (const [xs, ys] of paths) {
      const nodes = nodesOf({
        kind: "scatter",
        width: 480,
        height: 300,
        data: {
          categories: xs.map((_, i) => String(2016 + i)),
          series: [
            { name: "X", values: xs },
            { name: "Y", values: ys },
          ],
        },
        decorations: { valueAxis: true, categoryAxis: true, trajectory: true },
      });
      const trail = nodes.filter((n): n is LineNode => n.kind === "line" && /^trajectory-\d+$/.test(n.name ?? ""));
      const names = texts(nodes, /^label-/);
      expect(trail).toHaveLength(xs.length - 1);
      expect(names).toHaveLength(xs.length);
      expect(names.filter((n) => trail.some((l) => lineMeetsBox(l, tightBox(n)))).map((n) => n.text)).toEqual([]);
    }
  });
});

describe("a trail that covers a very large chart", () => {
  it("costs little more than the chart without it", () => {
    const n = 1000;
    const values = (k: number) => Array.from({ length: n }, (_, i) => (i * i * k + i) % 997);
    const timed = (trajectory: boolean) => {
      const from = performance.now();
      nodesOf({
        kind: "scatter",
        width: 7000,
        height: 7000,
        style: { fontSize: 4 },
        data: {
          categories: Array.from({ length: n }, (_, i) => `p${i}`),
          series: [
            { name: "X", values: values(7919) },
            { name: "Y", values: values(104729) },
          ],
        },
        decorations: { trajectory },
      });
      return performance.now() - from;
    };
    timed(false);
    expect(timed(true)).toBeLessThan(timed(false) * 4 + 1500);
  });
});

describe("a combo over a waterfall", () => {
  const combo = (horizontal: boolean) => ({
    kind: "combo",
    horizontal,
    width: 480,
    height: 300,
    secondaryAxis: true,
    combo: { columns: "waterfall" },
    data: {
      categories: ["Start", "Q1", "Q2", "Q3", "Q4", "End"],
      series: [
        { name: "Delta", values: [100, 20, -15, 25, -10, 0] },
        { name: "Margin %", type: "line", values: [40, 42, 38, 44, 41, 43] },
      ],
    },
    waterfall: { totalIndices: [5] },
    decorations: { segmentLabels: true, seriesLabels: true },
  });
  it.each([false, true])("keeps the line's marks off the bars' numbers (sideways: %s)", (horizontal) => {
    const nodes = nodesOf(combo(horizontal));
    const marks = rects(nodes, /^combo-marker-/);
    const numbers = texts(nodes, /^label-\d+$/);
    expect(marks).toHaveLength(6);
    expect(numbers.length).toBeGreaterThan(4);
    expect(numbers.filter((n) => marks.some((m) => meet(tightBox(n), m))).map((n) => n.text)).toEqual([]);
  });
});

describe("a sideways combo over a waterfall of narrow bars", () => {
  it("prints every number of the bars and of the line beside them, clear of the marks and in the slide's ink", () => {
    for (const [width, height] of [
      [480, 300],
      [300, 200],
    ]) {
      const nodes = nodesOf({
        kind: "combo",
        horizontal: true,
        width,
        height,
        combo: { columns: "waterfall" },
        data: {
          categories: ["Start", "Q1", "Q2", "Q3", "Q4", "End"],
          series: [
            { name: "Delta", values: [100, 2, -3, 4, -1, 0] },
            { name: "Level", type: "line", values: [100, 102, 99, 103, 102, 102] },
          ],
        },
        waterfall: { totalIndices: [5] },
        decorations: { segmentLabels: true },
      });
      const marks = rects(nodes, /^combo-marker-/);
      const bars = rects(nodes, /^bar-[1-4]$/);
      const small = texts(nodes, /^label-[1-4]$/);
      expect(small.map((n) => n.text)).toEqual(["+2", "-3", "+4", "-1"]);
      expect(small.filter((n) => [...marks, ...bars].some((m) => meet(tightBox(n), m))).map((n) => n.text)).toEqual([]);
      expect(new Set(small.map((n) => n.color)).size).toBe(1);
    }
  });
});

describe("the size key of a bubble chart", () => {
  const spots = [
    [70.5, 32.1, 94.1, 92.7, 31.7, 21.6, 35.9, 61.8, 26, 27.2, 68.5, 60.6],
    [50.1, 80.8, 86.1, 15.1, 43, 5.5, 59.4, 20.5, 10.8, 11.1, 42.2, 93.9],
    [54, 19.3, 21.1, 103.9, 65.8, 24.6, 39.9, 19, 79.4, 77, 96.8, 11.2],
  ];
  const bubble = (
    width: number,
    height: number,
    extra: { name: string; values: number[] },
    decorations: object,
    [xs, ys, sizes] = spots,
  ) =>
    nodesOf({
      kind: "bubble",
      width,
      height,
      data: {
        categories: Array.from({ length: 12 }, (_, i) => `P${i}`),
        series: [{ name: "X", values: xs }, { name: "Y", values: ys }, { name: "Size", values: sizes }, extra],
      },
      decorations: { segmentLabels: true, ...decorations },
    });

  it("keeps its numbers off the colour ramp's", () => {
    const crowded = [
      [29, 54, 80, 72, 41, 79, 61, 41, 13, 70, 23, 73],
      [54, 69, 65, 83, 23, 39, 32, 34, 58, 28, 43, 47],
      [93, 138, 176, 203, 197, 217, 41, 118, 72, 59, 57, 99],
    ];
    const color = { name: "Color", values: Array.from({ length: 12 }, (_, i) => i * 9 - 10) };
    for (const [w, h] of [
      [480, 300],
      [300, 300],
      [320, 220],
    ]) {
      const nodes = bubble(w, h, color, {}, crowded);
      const ramp = texts(nodes, /^color-legend-/).map(tightBox);
      expect(ramp.length).toBeGreaterThan(1);
      const met = texts(nodes, /^size-legend-label-/).filter((n) => ramp.some((r) => meet(tightBox(n), r)));
      expect(met.map((n) => n.text)).toEqual([]);
    }
  });

  it("leaves the trend's caption a place clear of the bubbles and its line", () => {
    const nodes = nodesOf({
      kind: "bubble",
      width: 400,
      height: 260,
      title: "B",
      data: {
        categories: ["Alpha", "Bravo", "Core", "Delta", "Echo", "Foxtrot", "Golf", "Hotel", "India", "Juliet"],
        series: [
          { name: "X", values: [12, 25, 40, 55, 62, 74, 30, 48, 18, 66] },
          { name: "Y", values: [30, 55, 42, 70, 35, 60, 22, 50, 64, 45] },
          { name: "Size", values: [10, 40, 90, 25, 55, 70, 15, 35, 60, 20] },
          { name: "Color", values: [5, 20, 34, 12, 50, 8, 40, 25, 60, 1] },
          { name: "Trend", values: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9].map((v) => 25 + v * 3.5) },
        ],
      },
      decorations: { quadrants: { x: 50, y: 50, labels: ["Question marks", "Stars", "Dogs", "Cash cows"] } },
    });
    const [caption] = texts(nodes, /^trend-stats$/).map(tightBox);
    const lines = nodes.filter((n): n is LineNode => n.kind === "line" && /^trend/.test(n.name ?? ""));
    const marks = nodes
      .filter((n): n is EllipseNode => n.kind === "ellipse" && /^point-/.test(n.name ?? ""))
      .map((n) => ({ x: n.cx - n.rx, y: n.cy - n.ry, w: 2 * n.rx, h: 2 * n.ry }));
    expect([lines.length > 0, marks.length]).toEqual([true, 10]);
    expect(lines.some((l) => lineMeetsBox(l, caption))).toBe(false);
    expect(marks.some((m) => meet(m, caption))).toBe(false);
  });

  it("stays where a quadrant's name can make room for it", () => {
    const at = [
      [53, 97, 22, 42, 55, 73, 85, 26, 16, 62, 63, 57],
      [31, 75, 42, 5, 43, 49, 98, 86, 71, 94, 9, 28],
      [50, 49, 94, 82, 66, 11, 12, 51, 79, 63, 47, 88],
    ];
    const quadrants = { x: 50, y: 47, labels: ["Question marks", "Stars", "Dogs", "Cash cows"] };
    const color = { name: "Color", values: [5, 40, 23, 47, 23, 27, 35, 40, 12, 12, 20, 39] };
    const nodes = bubble(300, 200, color, { quadrants }, at);
    const names = texts(nodes, /^quadrant-label-/);
    const key = texts(nodes, /^size-legend-label-/);
    expect([names.length, key.length]).toEqual([4, 2]);
    expect(key.filter((n) => names.some((q) => meet(tightBox(n), tightBox(q)))).map((n) => n.text)).toEqual([]);
  });

  it("keeps its numbers off the quadrants' names, and gives way where there is no room for both", () => {
    const group = { name: "Group", values: Array.from({ length: 12 }, (_, i) => 1 + (i % 3)) };
    const quadrants = { x: 30, y: 70, labels: ["Question marks", "Stars", "Dogs", "Cash cows"] };
    for (const [w, h] of [
      [640, 400],
      [320, 200],
    ]) {
      const nodes = bubble(w, h, group, { quadrants });
      const names = texts(nodes, /^quadrant-label-/);
      expect(names).toHaveLength(4);
      const key = texts(nodes, /^size-legend-label-/);
      if (w === 640) expect(key).toHaveLength(2);
      expect(key.filter((n) => names.some((q) => meet(tightBox(n), tightBox(q)))).map((n) => n.text)).toEqual([]);
    }
  });
});

describe("a sideways combo with more numbers than are moved apart", () => {
  it("still makes them small enough not to run into each other", () => {
    const [cats, lines] = [260, 40];
    const nodes = nodesOf({
      kind: "combo",
      horizontal: true,
      width: 640,
      height: 3500,
      data: {
        categories: Array.from({ length: cats }, (_, c) => `C${c}`),
        series: [
          { name: "B", values: Array(cats).fill(50) },
          ...Array.from({ length: lines }, (_, li) => ({
            name: `L${li}`,
            type: "line",
            values: Array.from({ length: cats }, (_, c) => ((li * 37 + c * 11) % 1000) + 100),
          })),
        ],
      },
      decorations: { segmentLabels: true },
    });
    const row = texts(nodes, /^combo-label-\d+-7$/).map(tightBox);
    expect(row.flatMap((a, i) => row.slice(i + 1).filter((b) => meet(a, b)))).toHaveLength(0);
  });
});

describe("the name of a sideways combo's line", () => {
  const named = (name: string, values: number[]) =>
    nodesOf({
      kind: "combo",
      horizontal: true,
      width: 480,
      height: 320,
      combo: { columns: "waterfall" },
      data: {
        categories: ["Q1", "Q2", "Q3", "Q4", "Q5", "Q6"],
        series: [
          { name: "Bars", values: [30, -10, 20, -25, 40, 15] },
          { name, type: "line", values },
        ],
      },
      decorations: { seriesLabels: true, segmentLabels: true },
    });

  it("is as wide as it needs, at the slide's own size", () => {
    const [name] = texts(named("Average selling price per unit", [36, 41, 33, 47, 38, 40]), /^combo-series-label-/);
    expect(name.fontSize).toBeGreaterThanOrEqual(10);
    expect(textWidth(name.text, name.fontSize)).toBeLessThanOrEqual(name.w);
  });

  it("keeps off the numbers and the totals of a Mekko's rows", () => {
    for (const [width, height, fontSize] of [
      [480, 300, 12],
      [640, 380, 12],
      [640, 380, 18],
    ]) {
      const nodes = nodesOf({
        kind: "combo",
        horizontal: true,
        width,
        height,
        secondaryAxis: true,
        combo: { columns: "mekko" },
        style: { fontSize },
        data: {
          categories: ["EMEA", "Americas", "APAC", "LatAm"],
          series: [
            { name: "Prod A", values: [30, 45, 20, 10] },
            { name: "Prod B", values: [20, 25, 30, 12] },
            { name: "Operating margin %", type: "line", values: [40, 42, 38, 44] },
          ],
        },
        decorations: { seriesLabels: true, segmentLabels: true },
      });
      const [name] = texts(nodes, /^combo-series-label-/);
      const others = texts(nodes, /^(total|label|combo-label|category)-/);
      expect(others.length).toBeGreaterThan(8);
      expect(name.fontSize).toBeGreaterThanOrEqual(6);
      expect(others.filter((n) => meet(tightBox(n), tightBox(name))).map((n) => n.text)).toEqual([]);
    }
  });

  it("keeps a Mekko's narrow number in its own segment", () => {
    const nodes = nodesOf({
      kind: "combo",
      horizontal: true,
      width: 200,
      height: 150,
      combo: { columns: "mekko" },
      data: {
        categories: ["Q0", "Category 1"],
        series: [
          { name: "Col Along name here", values: [4093, 4] },
          { name: "Col Blong name here", values: [2843, 244] },
          { name: "Cumulative trend line", type: "line", values: [143, 49] },
        ],
      },
      decorations: { segmentLabels: true, totals: true, seriesLabels: true, valueAxis: true, categoryAxis: true },
    });
    const boxes = texts(nodes, /^label-\d-0$/).map(tightBox);
    expect(boxes.length).toBe(2);
    expect(meet(boxes[0], boxes[1])).toBe(false);
  });

  it("draws every line's name in the air under a waterfall's last bar, not over its edge", () => {
    const nodes = nodesOf({
      kind: "combo",
      horizontal: true,
      width: 320,
      height: 420,
      combo: { columns: "waterfall" },
      waterfall: { totalIndices: [5] },
      data: {
        categories: [0, 1, 2, 3, 4, 5].map((i) => `Category ${i}`),
        series: [
          { name: "Col0", values: [9, 9, 49, -38, 123, -5] },
          { name: "Col1", values: [9, 13, 406, 948, -273, 656] },
          { name: "Share of total %", type: "line", values: [48, 16, 158, 14, 704, 1846] },
          { name: "Cumulative trend line", type: "line", values: [773, 7, 955, 1800, 2, 189] },
          { name: "Share of total %", type: "line", values: [19, 15, 142, 668, 129, 948] },
        ],
      },
      decorations: { seriesLabels: true, valueAxis: true, categoryAxis: true, segmentLabels: false, totals: true },
    });
    const names = texts(nodes, /^combo-series-label-/);
    const bars = rects(nodes, /^bar-/);
    expect(names.length).toBe(3);
    expect(names.filter((n) => bars.some((b) => meet(tightBox(n), b))).map((n) => n.text)).toEqual([]);
  });

  it("stands beside its line and not across it", () => {
    for (const text of ["Margin", "Average selling price per unit"]) {
      const nodes = named(text, [31, 38, 33, 45, 40, 36]);
      const [name] = texts(nodes, /^combo-series-label-/);
      const lines = nodes.filter((n) => n.kind === "line" && /^combo-line-/.test(n.name ?? ""));
      expect(lines.filter((l) => l.kind === "line" && lineMeetsBox(l, tightBox(name)))).toHaveLength(0);
    }
  });
});

describe("the names of a sideways combo's lines", () => {
  it("stand on two rows where one is too short for them", () => {
    const names = texts(
      nodesOf({
        kind: "combo",
        horizontal: true,
        combo: { columns: "waterfall" },
        width: 320,
        height: 380,
        style: { fontSize: 12 },
        data: {
          categories: ["C0", "C1", "C2", "C3"],
          series: [
            { name: "B", values: [83, 58, 31, 33] },
            { name: "Cost", type: "line", values: [89, 80, 95, 34] },
            { name: "Share 1", type: "line", values: [74, 84, 92, 21] },
            { name: "Cost 2", type: "line", values: [30, 74, 79, 55] },
          ],
        },
        decorations: { seriesLabels: true, segmentLabels: true },
      }),
      /^combo-series-label-/,
    );
    expect(names.map((n) => n.text)).toEqual(["Cost", "Share 1", "Cost 2"]);
    const boxes = names.map(tightBox);
    expect(boxes.some((a, i) => boxes.slice(i + 1).some((b) => meet(a, b)))).toBe(false);
  });
});

describe("a waterfall's total bar on a grey slide", () => {
  it("stands out from every grey", () => {
    for (let g = 0; g < 256; g += 3) {
      const background = `#${g.toString(16).padStart(2, "0").repeat(3)}`;
      const nodes = nodesOf({
        kind: "waterfall",
        width: 300,
        height: 200,
        style: { background },
        waterfall: { totalIndices: [0] },
        data: { categories: ["a", "b"], series: [{ name: "D", values: [10, 5] }] },
      });
      const bar = rects(nodes, /^bar-0$/)[0];
      expect(contrastRatio(String(bar.fill), background), background).toBeGreaterThanOrEqual(1.5);
    }
  });
});

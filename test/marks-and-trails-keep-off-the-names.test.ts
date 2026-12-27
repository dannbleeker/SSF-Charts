import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { contrastRatio } from "../src/core/color";
import { tightBox } from "../src/core/collide";
import { lineMeetsBox } from "../src/core/layout/line-labels";
import type { LineNode, RectNode, SceneNode, TextNode } from "../src/core/scene";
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

describe("a combo over a waterfall", () => {
  const combo = (horizontal: boolean) => ({
    kind: "combo",
    horizontal,
    width: 480,
    height: horizontal ? 360 : 300,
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

import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox, overlaps } from "../src/core/collide";
import { contrastRatio } from "../src/core/color";
import type { SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const draw = (cfg: object) => buildChart({ width: 480, height: 300, ...cfg } as unknown as ChartConfig).nodes;
const texts = (nodes: SceneNode[], name: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && name.test(n.name ?? ""));
const rects = (nodes: SceneNode[], name: RegExp) =>
  nodes.flatMap((n) => (n.kind === "rect" && name.test(n.name ?? "") ? [n] : []));

const dark = { background: "#101820", text: "#ffffff", mutedText: "#c8c8c8" };
const NAMES = ["Alpha", "Bravo", "Charlie", "Delta", "Echo", "Foxtrot", "Golf", "Hotel", "India", "Juliet"];
const X = [26, 48, 28, 98, 23, 70, 64, 23, 75, 96];
const POINTS = [
  { name: "X", values: X },
  { name: "Y", values: [94, 58, 43, 18, 31, 43, 58, 23, 73, 71] },
];

it("the numbers of a waterfall's second axis stand beside the last bar, not on it", () => {
  const nodes = draw({
    kind: "combo",
    combo: { columns: "waterfall" },
    secondaryAxis: true,
    data: {
      categories: ["Start", "Q1", "End"],
      series: [
        { name: "Bridge", values: [100, 20, 120] },
        { name: "Margin", type: "line", values: [40, 42, 43] },
      ],
      totals: [2],
    },
  });
  const numbers = texts(nodes, /^secondary-axis$/);
  expect(numbers.length).toBeGreaterThan(3);
  const bars = nodes.flatMap((n) => (n.kind === "rect" && n.w > 30 && n.h > 30 ? [n.x + n.w] : []));
  expect(Math.min(...numbers.map((n) => n.x))).toBeGreaterThanOrEqual(Math.max(...bars) - 1);
});

it("a label over a pale band on a dark slide is drawn in an ink that reads there", () => {
  const bands = [{ axis: "y", from: 40, to: 60, color: "#e8f0e4" }];
  const line = draw({
    kind: "line",
    style: dark,
    data: { categories: ["Q1", "Q2", "Q3", "Q4"], series: [{ name: "A", values: [30, 51, 48, 70] }] },
    decorations: { segmentLabels: true, bands },
  });
  const inks = new Map(line.flatMap((n) => (n.kind === "text" ? [[n.text, n.color]] : [])));
  for (const inside of ["51", "48"]) expect(contrastRatio(inks.get(inside)!, "#e8f0e4")).toBeGreaterThan(4);
  for (const outside of ["30", "70"]) expect(inks.get(outside)).toBe("#ffffff");
  const dots = draw({
    kind: "scatter",
    style: dark,
    data: { categories: NAMES, series: POINTS },
    decorations: { bands },
  });
  expect(contrastRatio(texts(dots, /^label-6$/)[0].color, "#e8f0e4")).toBeGreaterThan(4);
  // A number on a bar over the band keeps the bar's ink.
  const bar = (b: object[]) =>
    texts(
      draw({
        kind: "stacked",
        data: { categories: ["a"], series: [{ name: "A", values: [100] }] },
        decorations: { segmentLabels: true, bands: b },
      }),
      /^label|^seg-label/,
    ).map((n) => n.color);
  expect(bar([])).toHaveLength(1);
  expect(bar([{ axis: "y", from: 0, to: 100, color: "#ffffff" }])).toEqual(bar([]));
});

it("a red caption on a grey slide is drawn in the text's colour", () => {
  const caption = (background: string) =>
    texts(
      draw({
        kind: "scatter",
        style: { background, text: "#111111" },
        data: { categories: NAMES, series: [...POINTS, { name: "Trend", values: [1] }] },
      }),
      /^trend-stats$/,
    )[0]?.color;
  expect(caption("#8a8a8a")).toBe("#111111");
  expect(caption("#ffffff")).toBe("#e34948");
});

it("the size key and the points' names keep off the bars beside the plot", () => {
  const data = {
    categories: NAMES,
    series: [...POINTS, { name: "Size", values: [10, 20, 30, 40, 50, 60, 70, 80, 90, 15] }],
  };
  const bubble = draw({ kind: "bubble", data, decorations: { marginals: "x" } });
  const over = rects(bubble, /^marginal/);
  expect(over.length).toBeGreaterThan(2);
  const foot = Math.max(...over.map((r) => r.y + r.h));
  for (const n of texts(bubble, /^size-legend-label/)) expect(tightBox(n).y).toBeGreaterThanOrEqual(foot - 1);

  const both = draw({ kind: "scatter", data: { categories: NAMES, series: POINTS }, decorations: { marginals: "y" } });
  const names = texts(both, /^label-/);
  expect(names).toHaveLength(NAMES.length);
  expect(rects(both, /^marginal/).length).toBeGreaterThan(2);
  for (const r of rects(both, /^marginal/)) for (const n of names) expect(overlaps(tightBox(n), r)).toBe(false);
});

it("the groups' names beside a colour ramp get the rows they wrap to", () => {
  const nodes = draw({
    kind: "scatter",
    width: 300,
    height: 200,
    scatter: { markers: ["circle", "diamond"] },
    data: {
      categories: NAMES,
      series: [...POINTS, { name: "Color", values: X }, { name: "Group", values: [1, 2, 3, 1, 2, 3, 1, 2, 3, 1] }],
    },
  });
  const top = Math.min(...nodes.flatMap((n) => (n.kind === "line" && n.name?.startsWith("gridline") ? [n.y1] : [])));
  const group = nodes.filter((n): n is TextNode => n.kind === "text" && /^Group \d$/.test(n.text));
  expect(group).toHaveLength(3);
  for (const n of group) expect(tightBox(n).y + tightBox(n).h).toBeLessThanOrEqual(top + 1);
});

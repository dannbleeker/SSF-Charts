import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import type { SceneNode, TextNode } from "../src/core/scene";

const build = (cfg: object) => buildChart(cfg as never).nodes;
const text = (nodes: SceneNode[], name: string) =>
  nodes.find((n): n is TextNode => n.kind === "text" && n.name === name);

it("the difference arrow's caption goes over the head rather than on the next column", () => {
  const nodes = build({
    kind: "stacked",
    width: 480,
    height: 300,
    title: "Revenue",
    data: {
      categories: ["FY20", "FY21", "FY22", "FY23", "FY24", "FY25"],
      series: [
        { name: "Enterprise", values: [100, 112, 125, 140, 157, 176] },
        { name: "SMB", values: [50, 53, 55, 58, 61, 64] },
      ],
    },
    decorations: { totals: true, categoryAxis: true, difference: { from: 1, to: 4 } },
    style: { fontSize: 12 },
  });
  const caption = tightBox(text(nodes, "diff-label")!);
  for (const n of nodes)
    if ((n.kind === "rect" && n.fill) || (n.kind === "text" && n.text && n.name !== "diff-label"))
      expect(overlaps(caption, n.kind === "text" ? tightBox(n) : n), n.name).toBe(false);
});

it("a growth caption with no room by its arrow is left out, not put on the columns further off", () => {
  const nodes = build({
    kind: "clustered",
    width: 240,
    height: 300,
    title: "Sales by quarter",
    data: {
      categories: ["2015", "2016", "2017", "2018", "2019", "2020", "2021", "2022", "2023"],
      series: [
        { name: "S0", values: [73, 12, 34, 96, 40, 86, 28, 35, 60] },
        { name: "S1", values: [33, 15, 64, 10, 53, 99, 27, 24, 42] },
        { name: "S2", values: [33, 81, 14, 14, 48, 72, 57, 77, 86] },
      ],
    },
    decorations: { seriesLabels: false, cagr: { from: 7, to: 8 }, totals: true, valueAxis: true },
    style: { fontSize: 14 },
  });
  const arrow = nodes.find((n) => n.kind === "line" && n.name === "cagr-line");
  expect(arrow, "the arrow itself is drawn").toBeDefined();
  const caption = text(nodes, "cagr-label");
  if (caption && arrow?.kind === "line")
    expect(tightBox(caption).x + tightBox(caption).w).toBeGreaterThanOrEqual(Math.min(arrow.x1, arrow.x2));
});

it("a point's label goes round a quadrant's name", () => {
  const nodes = build({
    kind: "bubble",
    width: 480,
    height: 300,
    title: "Map",
    data: {
      categories: ["Alpha", "Foxtrot", "Golf"],
      series: [
        { name: "X", values: [12, 62, 90] },
        { name: "Y", values: [8, 38, 72] },
        { name: "Size", values: [20, 25, 90] },
      ],
    },
    decorations: {
      quadrants: {
        x: 50,
        y: 40,
        labels: [
          "High growth, low margin",
          "High growth, high margin",
          "Low growth, low margin",
          "Low growth, high margin",
        ],
      },
    },
    style: { fontSize: 12 },
  });
  const names = nodes.filter(
    (n): n is TextNode => n.kind === "text" && /^quadrant-label-/.test(n.name ?? "") && !!n.text,
  );
  expect(names).toHaveLength(4);
  for (const i of [0, 1, 2])
    for (const name of names)
      expect(overlaps(tightBox(text(nodes, `label-${i}`)!), tightBox(name)), name.text).toBe(false);
});

it("a sideways gap's label takes the side where it fits at its own size", () => {
  const nodes = build({
    kind: "waterfall",
    horizontal: true,
    width: 960,
    height: 540,
    title: "Bridge vs target",
    data: {
      categories: ["FY24", "Price", "Volume", "Mix", "FX", "Churn", "FY25"],
      series: [
        { name: "Revenue", values: [1200, 85, 140, -32, -45, -60, 0] },
        { name: "Target", values: [1200, 1290, 1400, 1380, 1350, 1330, 1420] },
      ],
    },
    waterfall: { totalIndices: [0, 6] },
    decorations: { segmentLabels: true, categoryAxis: true, valueAxis: true },
    style: { fontSize: 18 },
  });
  const gaps = nodes.filter((n): n is TextNode => n.kind === "text" && n.text.startsWith("Gap "));
  expect(gaps.length).toBeGreaterThan(3);
  expect(new Set(gaps.map((g) => g.fontSize)).size).toBe(1);
});

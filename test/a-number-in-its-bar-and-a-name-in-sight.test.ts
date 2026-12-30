import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import type { LineNode, RectNode, SceneNode, TextNode } from "../src/core/scene";

const named = (nodes: SceneNode[], name: string) => nodes.find((n) => n.name === name)!;
const ink = (t: TextNode) => {
  const b = tightBox(t);
  return { ...b, y: b.y + b.h * 0.2, h: b.h * 0.6 };
};

it("keeps a step's number off the zero line when an axis break moves it", () => {
  const nodes = buildChart({
    kind: "waterfall",
    width: 480,
    height: 300,
    title: "Cash bridge",
    data: { categories: ["Start", "Costs", "End"], series: [{ name: "Cash", values: [650, -700, null] }] },
    waterfall: { totalIndices: [2] },
    axisBreak: { from: 50, to: 600 },
  }).nodes;
  const number = ink(named(nodes, "label-1") as TextNode);
  const zero = (named(nodes, "baseline") as LineNode).y1;
  expect(zero > number.y && zero < number.y + number.h).toBe(false);
});

it("moves a series name out from under a bubble that cannot move off it", () => {
  const nodes = buildChart({
    kind: "line",
    width: 320,
    height: 160,
    style: { fontSize: 14 },
    title: "Revenue by region",
    data: {
      categories: ["Q1", "Q2", "Q3", "Q4", "Q5", "Q6"],
      series: [
        { name: "South America", values: [21, 44, 47, 37, 78, 134] },
        { name: "Wholesale 1", values: [49, 32, 41, 68, 37, 103] },
        { name: "Retail 2", values: [47, 51, 53, 79, 45, 149] },
      ],
    },
    decorations: { callouts: [{ text: "Record high after the new contract", category: 4 }] },
  }).nodes;
  const bubble = named(nodes, "callout-box-0") as RectNode;
  const names = [0, 1, 2].map((s) => ink(named(nodes, `series-label-${s}`) as TextNode));
  for (const name of names) expect(overlaps(name, bubble)).toBe(false);
});

it.each(["stacked100", "mekko"] as const)("reads the named series in a difference on a %s chart", (kind) => {
  const nodes = buildChart({
    kind,
    width: 480,
    height: 300,
    data: {
      categories: ["2023", "2024", "2025"],
      series: [
        { name: "Ours", values: [18, 24, 30] },
        { name: "Rest", values: [60, 62, 69] },
      ],
    },
    decorations: { difference: { from: 0, to: 2, series: 0 } },
  }).nodes;
  expect((named(nodes, "diff-label") as TextNode).text).toBe("+67%");
});

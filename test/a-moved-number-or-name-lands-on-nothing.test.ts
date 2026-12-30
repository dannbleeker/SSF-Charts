import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { cutOf } from "../src/core/layout/frame";
import { overlaps, tightBox } from "../src/core/collide";
import type { LineNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const letters = (t: TextNode) => {
  const b = tightBox(t);
  return { ...b, y: b.y + b.h * 0.2, h: b.h * 0.6 };
};
const named = (nodes: SceneNode[], name: string) => nodes.find((n) => n.name === name)!;

const onText: [string, ChartConfig][] = [
  [
    "a line's numbers",
    {
      kind: "line",
      width: 320,
      height: 300,
      data: {
        categories: ["Q1", "Q2", "Q3", "Q4", "Q5", "Q6", "Q7", "Q8"],
        series: [
          { name: "Wholesale 1", values: [111, 103, 102, 98, 103, 105, 124, 47] },
          { name: "Retail 2", values: [130, 84, 49, 68, 49, 59, 14, 97] },
          { name: "East", values: [74, 148, 65, 53, 30, 110, 135, 94] },
          { name: "Online", values: [83, 130, 145, 91, 11, 111, 60, 138] },
          { name: "North", values: [81, 69, 145, 53, 84, 122, 11, 109] },
          { name: "Research and development", values: [89, 66, 90, 41, 41, 101, 35, 30] },
          { name: "EMEA", values: [147, 29, 126, 50, 91, 11, 66, 53] },
        ],
      },
      style: { fontSize: 14 },
      decorations: { callouts: [{ text: "Price change in Q3", category: 5 }], totals: true },
      title: "Revenue by region",
      footnote: "Source: invented",
    },
  ],
  [
    "the footnote",
    {
      kind: "combo",
      width: 480,
      height: 300,
      data: {
        categories: ["2019", "2020", "2021", "2022", "2023", "2024"],
        series: [
          { name: "Research and development", values: [83, 23, 25, -5, 68, 65] },
          { name: "A", values: [692, 90, -688, 6, 49, -77] },
          { name: "North", values: [31, -74, 867, 60, 83, -9] },
          { name: "EMEA", values: [-50, 21, -14, 56, 58, 81] },
          { name: "Direct to consumer", values: [-22, 19, 7, 37, 699, 78], type: "line" },
        ],
      },
      decorations: {
        callouts: [
          { text: "Record high after the new contract", category: 3, series: 0 },
          { text: "Price change", category: 2 },
          { text: "Launch", category: 4, series: 0 },
        ],
      },
      style: { fontSize: 18 },
      title: "Revenue by segment",
      footnote: "Source: company accounts and own estimates, 2025",
    },
  ],
];

describe("a series name moved out from under a bubble", () => {
  it.each(onText)("does not land on %s", (_what, cfg) => {
    const nodes = buildChart(cfg).nodes;
    const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && !/^callout-/.test(n.name ?? ""));
    const isName = (t: TextNode) => /series-label-/.test(t.name ?? "");
    const hits = texts
      .filter(isName)
      .flatMap((name) => texts.filter((t) => !isName(t) && overlaps(letters(name), letters(t))).map((t) => t.text));
    expect(hits).toEqual([]);
  });

  // 256 names under 256 bubbles took seconds.
  it("is looked for within a budget on a crafted chart", () => {
    const cfg: ChartConfig = {
      kind: "stacked",
      width: 200,
      height: 5000,
      style: { fontSize: 7 },
      data: {
        categories: ["a", "b"],
        series: Array.from({ length: 256 }, (_, i) => ({ name: `\u00e9${i}`, values: [1, 1] })),
      },
      decorations: {
        seriesLabels: true,
        callouts: Array.from({ length: 256 }, (_, i) => ({ text: "x", category: 1, series: i, dx: 80, dy: -10 })),
      },
    };
    const start = performance.now();
    buildChart(cfg);
    expect(performance.now() - start).toBeLessThan(1500);
  });
});

it("moves a waterfall's number off the zero line where the line is over the cut", () => {
  const nodes = buildChart({
    kind: "waterfall",
    width: 480,
    height: 360,
    data: { categories: ["Start", "Swing", "End"], series: [{ name: "d", values: [-200, 220, null] }] },
    waterfall: { totalIndices: [2] },
    decorations: { segmentLabels: true },
    axisBreak: { from: -160, to: -20 },
  }).nodes;
  const number = letters(named(nodes, "label-1") as TextNode);
  const zero = (named(nodes, "baseline") as LineNode).y1;
  expect(zero > number.y && zero < number.y + number.h).toBe(false);
});

it("keeps a combo column's number out of the cut of a broken axis", () => {
  const nodes = buildChart({
    kind: "combo",
    width: 480,
    height: 300,
    data: {
      categories: ["2022", "2023", "2024", "2025"],
      series: [
        { name: "Sales", values: [-826, 859, 901, 814] },
        { name: "Margin %", type: "line", values: [6, 24, 16, 28] },
      ],
    },
    axisBreak: { from: 100, to: 750 },
  }).nodes;
  const cut = cutOf(nodes)!;
  const number = letters(nodes.find((n): n is TextNode => n.kind === "text" && n.text === "814")!);
  expect(number.y + number.h <= cut.from || number.y >= cut.to).toBe(true);
});
